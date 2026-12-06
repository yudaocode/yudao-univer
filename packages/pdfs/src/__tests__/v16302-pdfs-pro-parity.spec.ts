import { HorizontalAlign, ImageSourceType, LocaleType, Univer } from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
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
import { FPdf } from '../facade';
import {
  emuToPt,
  PDF_TABLE_THEME_PRESETS,
  PdfAnnotationType,
  PdfListKind,
  PdfListPresetId,
  PdfObjectType,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
  ptToEmu,
  resolvePdfTableThemePreset,
  UniverPdfEditorPlugin,
  UniverPdfsExchangeClientPlugin,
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

function makeTinyPngDataUri(): string {
  // Valid 1x1 RGB PNG base64
  return 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
}

describe('v1.6.302 Univer PDFs Pro 1.6.3 clean-room parity suite', () => {
  it('1. executes the entire 4-page official pdfs.tsx tour workflow with zero modifications and exports valid 4-page PDF bytes', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    univer.registerPlugin(UniverPdfEditorPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // Exact `seedPdf` workflow from `components/univer/pdfs.tsx`
    const pdf = univerAPI.createPdf({
      id: 'pdfs-home-demo',
      name: 'Univer PDFs · An editable field guide',
    });
    const cover = pdf.getPageByIndex(0);
    expect(cover).not.toBeNull();
    if (!cover) return;

    const ink = '#182433';
    const muted = '#5A6878';
    const blue = '#174A7E';
    const cyan = '#24748A';
    const accent = '#B45336';
    const rule = '#CBD3DC';
    const soft = '#EDF2F5';
    const serif = 'Times New Roman';
    const sans = 'Helvetica';
    const bodyFontSize = 10.5;
    const leadFontSize = 11.5;
    const captionFontSize = 8.5;
    const labelFontSize = 9;
    const tablePresets = univerAPI.getPdfTableThemePresets();
    const horizontalTablePreset = tablePresets.find(
      ({ id }) => id === 'univerNeutralHorizontalLines'
    );
    const softTablePreset = tablePresets.find(({ id }) => id === 'univerNeutralSoftGrid');
    expect(horizontalTablePreset).toBeDefined();
    expect(softTablePreset).toBeDefined();
    expect(horizontalTablePreset?.group).toBe('neutral');
    expect(softTablePreset?.group).toBe('neutral');

    const addPageFrame = (page: typeof cover, pageNumber: number, section: string) => {
      page
        .insertTextBox({
          text: `UNIVER PDFs  /  ${section}`,
          left: 42,
          top: 24,
          width: 420,
          height: 16,
          fontSize: 7.5,
          fontFamily: sans,
          fill: blue,
        })
        .setTextStyle({ bold: true, charSpacing: 1 });
      page
        .insertTextBox({
          text: String(pageNumber).padStart(2, '0'),
          left: 512,
          top: 22,
          width: 40,
          height: 18,
          fontSize: 9,
          fontFamily: sans,
          fill: muted,
        })
        .setTextStyle({ bold: true, charSpacing: 1 });
      page.insertDivider({
        left: 42,
        top: 48,
        width: 511,
        strokeColor: rule,
        strokeWidth: 0.7,
      });
      page.insertDivider({
        left: 42,
        top: 786,
        width: 511,
        strokeColor: rule,
        strokeWidth: 0.7,
      });
      page.insertTextBox({
        text: 'UNIVER PDFs  ·  An editable product guide  ·  docs.univer.ai',
        left: 42,
        top: 798,
        width: 390,
        height: 14,
        fontSize: 7,
        fontFamily: sans,
        fill: muted,
      });
      page.insertTextBox({
        text: `PAGE ${String(pageNumber).padStart(2, '0')}`,
        left: 492,
        top: 798,
        width: 60,
        height: 14,
        fontSize: 7,
        fontFamily: sans,
        fill: muted,
      });
    };

    addPageFrame(cover, 1, 'MEET UNIVER PDFs');
    cover
      .insertTextBox({
        text: 'UNIVER PDFs  ·  CREATE, EDIT & REVIEW',
        left: 42,
        top: 74,
        width: 360,
        height: 18,
        fontSize: 8,
        fontFamily: sans,
        fill: accent,
      })
      .setTextStyle({ bold: true, charSpacing: 1.1 });
    const heroTitle = cover
      .insertTextBox({
        text: 'A PDF can be a workspace.',
        left: 42,
        top: 102,
        width: 511,
        height: 36,
        fontSize: 25,
        fontFamily: serif,
        fill: ink,
      })
      .setTextStyle({ bold: true });
    cover
      .insertTextBox({
        text: 'Meet Univer PDFs.',
        left: 42,
        top: 140,
        width: 511,
        height: 36,
        fontSize: 25,
        fontFamily: serif,
        fill: ink,
      })
      .setTextStyle({ bold: true });
    const leadPara = cover.insertParagraph({
      text: 'Text, tables, lists, and annotations — brought together on editable pages.',
      left: 42,
      top: 198,
      width: 500,
      height: 34,
      fontSize: 11,
      fontFamily: serif,
      fill: muted,
    });
    cover
      .insertTextBox({
        text: 'UNIVER PDFs  /  INTERACTIVE FIELD GUIDE',
        left: 42,
        top: 244,
        width: 430,
        height: 20,
        fontSize: 9,
        fontFamily: sans,
        fill: blue,
      })
      .setTextStyle({ bold: true });
    cover.insertParagraph({
      text: 'This guide introduces the editor using its own page objects.\nSelect an object, edit its content, and explore the toolbar.',
      left: 42,
      top: 270,
      width: 500,
      height: 36,
      fontSize: 7.5,
      fontFamily: sans,
      fill: muted,
    });
    cover.insertDivider({
      left: 42,
      top: 320,
      width: 511,
      strokeColor: blue,
      strokeWidth: 1.5,
    });
    cover
      .insertTextBox({
        text: 'MEET PDFs',
        left: 42,
        top: 342,
        width: 72,
        height: 18,
        fontSize: 8,
        fontFamily: sans,
        fill: blue,
      })
      .setTextStyle({ bold: true, charSpacing: 1.2 });
    cover.insertParagraph({
      text: 'I’m Univer PDFs, a PDF workspace inside your application. This introduction is built from text boxes, paragraphs, tables, and dividers.',
      left: 128,
      top: 337,
      width: 425,
      height: 112,
      fontSize: bodyFontSize,
      fontFamily: serif,
      fill: ink,
    });

    const featureSummary = cover.insertTable({
      rowCount: 2,
      columnCount: 3,
      cellTexts: [
        'EDIT TEXT',
        'STYLE TABLES',
        'REVIEW A PAGE',
        'Titles & paragraphs',
        'Cells & alignment',
        'Highlights & underlines',
      ],
      left: 42,
      top: 508,
      width: 511,
      height: 74,
    });
    if (softTablePreset) {
      featureSummary.setTheme({ styleId: softTablePreset.id, options: { firstRow: true } });
    }
    for (let column = 0; column < 3; column += 1) {
      featureSummary.getCell(0, column).setStyle({
        fill: { color: blue },
        fontColor: '#FFFFFF',
        horizontalAlignment: univerAPI.Enum.HorizontalAlign.CENTER,
        verticalAlign: univerAPI.Enum.PdfTableCellVerticalAlign.MIDDLE,
      });
      featureSummary.getCell(1, column).setStyle({
        fill: { color: soft },
        fontColor: ink,
        horizontalAlignment: univerAPI.Enum.HorizontalAlign.CENTER,
        verticalAlign: univerAPI.Enum.PdfTableCellVerticalAlign.MIDDLE,
      });
    }

    const structure = pdf.insertPage();
    addPageFrame(structure, 2, 'COMPOSE & STRUCTURE');
    structure
      .insertTextBox({
        text: '2  Build a page from useful parts',
        left: 42,
        top: 72,
        width: 511,
        height: 34,
        fontSize: 20,
        fontFamily: serif,
        fill: ink,
      })
      .setTextStyle({ bold: true });
    structure.insertParagraph({
      text: 'Give content a structure with editable text, tables, rules, and carefully placed page objects.',
      left: 42,
      top: 116,
      width: 500,
      height: 40,
      fontSize: leadFontSize,
      fontFamily: serif,
      fill: muted,
    });
    const objectGuide = structure.insertTable({
      rowCount: 6,
      columnCount: 2,
      cellTexts: [
        'Object',
        'Use it for',
        'Text box',
        'A title or a label',
        'Paragraph',
        'Longer content',
        'Table',
        'Structured details',
        'Divider',
        'Visual separation',
        'Annotation',
        'Review & emphasis',
      ],
      left: 311,
      top: 200,
      width: 242,
      height: 174,
    });
    if (horizontalTablePreset) {
      objectGuide.setTheme({ styleId: horizontalTablePreset.id, options: { firstRow: true } });
    }
    structure
      .insertTextBox({
        text: 'Your content + editable objects + a clear layout = a useful PDF workspace',
        left: 66,
        top: 454,
        width: 463,
        height: 30,
        fontSize: 11,
        fontFamily: serif,
        fill: ink,
      })
      .setTextStyle({ italic: true });
    const ulAnnot = structure.insertAnnotation({
      annotationType: univerAPI.Enum.PdfAnnotationType.UNDERLINE,
      left: 64,
      top: 473,
      width: 466,
      height: 12,
      markup: { color: cyan, opacity: 0.7 },
    });

    const review = pdf.insertPage();
    addPageFrame(review, 3, 'REVIEW & ANNOTATE');
    const proofLines = [
      {
        label: 'REPLACE',
        text: 'A PDF is only for reading.',
        type: univerAPI.Enum.PdfAnnotationType.STRIKEOUT,
        color: '#DC2626',
      },
      {
        label: 'EMPHASIZE',
        text: 'Keep the important detail visible.',
        type: univerAPI.Enum.PdfAnnotationType.UNDERLINE,
        color: blue,
      },
      {
        label: 'REVISIT',
        text: 'Review this paragraph with your team.',
        type: univerAPI.Enum.PdfAnnotationType.HIGHLIGHT,
        color: '#FBBF24',
      },
    ] as const;
    proofLines.forEach((line, index) => {
      const top = 208 + index * 64;
      review
        .insertTextBox({
          text: line.label,
          left: 42,
          top,
          width: 108,
          height: 16,
          fontSize: labelFontSize,
          fontFamily: sans,
          fill: line.color,
        })
        .setTextStyle({ bold: true });
      review.insertTextBox({
        text: line.text,
        left: 170,
        top,
        width: 376,
        height: 20,
        fontSize: 11,
        fontFamily: serif,
        fill: ink,
      });
      review.insertAnnotation({
        annotationType: line.type,
        left: 168,
        top: top + 2,
        width: 292,
        height: 14,
        markup: {
          color: line.color,
          opacity: line.type === univerAPI.Enum.PdfAnnotationType.HIGHLIGHT ? 0.35 : 0.85,
        },
      });
    });

    const reviewChecklist = review.insertTable({
      rowCount: 6,
      columnCount: 5,
      cellTexts: [
        'Try this',
        'Text',
        'Table',
        'Page',
        'Done?',
        'Edit a title',
        'Yes',
        '—',
        '—',
        'Try it',
        'Change a cell',
        '—',
        'Yes',
        '—',
        'Try it',
        'Add a highlight',
        '—',
        '—',
        'Yes',
        'Try it',
        'Move an object',
        'Yes',
        '—',
        'Yes',
        'Try it',
        'Add a page',
        '—',
        '—',
        'Yes',
        'Try it',
      ],
      left: 42,
      top: 446,
      width: 511,
      height: 202,
    });
    if (horizontalTablePreset) {
      reviewChecklist.setTheme({ styleId: horizontalTablePreset.id, options: { firstRow: true } });
    }
    for (let row = 0; row < 6; row += 1) {
      for (let column = 1; column < 5; column += 1) {
        reviewChecklist.getCell(row, column).setStyle({
          horizontalAlignment: univerAPI.Enum.HorizontalAlign.CENTER,
          verticalAlign: univerAPI.Enum.PdfTableCellVerticalAlign.MIDDLE,
        });
      }
    }

    const practice = pdf.insertPage();
    addPageFrame(practice, 4, 'YOUR TURN');
    practice.insertParagraph({
      text: 'Turn this guide into a product sheet, a how-to document, or a review checklist.',
      left: 42,
      top: 622,
      width: 511,
      height: 68,
      fontSize: captionFontSize,
      fontFamily: serif,
      fill: muted,
    });
    const tourSteps = [
      'Edit the cover title and write a short introduction.',
      'Change a table cell and try a different alignment.',
      'Add an annotation to a detail you want to revisit.',
      'Add a page and build a layout of your own.',
    ];
    tourSteps.forEach((text, index) => {
      practice
        .insertList({
          text,
          kind: univerAPI.Enum.PdfListKind.ORDERED,
          preset: univerAPI.Enum.PdfListPresetId.ORDERED_DECIMAL_DOT,
          left: 42,
          top: 454 + index * 29,
          width: 511,
          height: 27,
          fontSize: bodyFontSize,
          fontFamily: serif,
          fill: ink,
        })
        .setStartNumber(index + 1);
    });

    // Verify model fidelity of all authored pages and elements
    expect(pdf.getPages()).toHaveLength(4);
    expect(heroTitle.getStyle()).toMatchObject({
      fontSize: 25,
      fontFamily: 'Times New Roman',
      color: ink,
      fill: ink,
      fontWeight: 'bold',
      bold: true,
    });
    expect(leadPara.getStyle()).toMatchObject({
      fontSize: 11,
      fontFamily: 'Times New Roman',
      color: muted,
    });

    expect(featureSummary.getRowCount()).toBe(2);
    expect(featureSummary.getColumnCount()).toBe(3);
    expect(featureSummary.getStyle().showHead).toBe(false);
    expect(featureSummary.getCell(0, 0).getText()).toBe('EDIT TEXT');
    expect(featureSummary.getCell(1, 2).getText()).toBe('Highlights & underlines');
    expect(featureSummary.getCell(0, 0).getStyle()).toMatchObject({
      backgroundColor: blue,
      fill: { color: blue },
      color: '#FFFFFF',
      fontColor: '#FFFFFF',
      textAlign: 'center',
      horizontalAlignment: HorizontalAlign.CENTER,
      verticalAlign: PdfTableCellVerticalAlign.MIDDLE,
    });
    expect(featureSummary.getTheme()).toMatchObject({
      styleId: 'univerNeutralSoftGrid',
      options: { firstRow: true },
    });
    expect(() => featureSummary.getCell(2, 0)).toThrow(RangeError);

    expect(ulAnnot.getMarkup()).toMatchObject({
      annotationType: PdfAnnotationType.UNDERLINE,
      color: cyan,
      opacity: 0.7,
    });

    const practiceLists = practice.getLists();
    expect(practiceLists).toHaveLength(4);
    expect(practiceLists.map((l) => l.getItems()[0])).toEqual(tourSteps);
    expect(practiceLists.map((l) => l.getStartNumber())).toEqual([1, 2, 3, 4]);
    expect(practiceLists[0].getPreset()).toBe(PdfListPresetId.ORDERED_DECIMAL_DOT);
    expect(practiceLists[0].getData().style).toMatchObject({
      fontSize: bodyFontSize,
      fontFamily: serif,
      color: ink,
    });

    // Export to PDF bytes and verify valid %PDF- header + 4 pages + rendered streams
    const pdfBytes = await pdf.exportPdf();
    const headerAscii = new TextDecoder('ascii').decode(pdfBytes.subarray(0, 5));
    expect(headerAscii).toBe('%PDF-');
    const parsedDoc = await PDFDocument.load(pdfBytes);
    expect(parsedDoc.getPageCount()).toBe(4);
    const coverStream = decodePageStreamLatin1(parsedDoc, 0);
    expect(coverStream).toContain('1 Tc');
    expect(coverStream.length).toBeGreaterThan(200);

    univer.dispose();
  });

  it('2. exposes all 64 univer* table theme presets + 5 legacy presets and resolves cross-suite theme IDs', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const presets = univerAPI.getPdfTableThemePresets();
    const univerPresets = presets.filter((p) => p.id.startsWith('univer'));
    expect(univerPresets).toHaveLength(64);
    expect(presets).toHaveLength(69); // 5 legacy + 64 univer*
    expect(PDF_TABLE_THEME_PRESETS).toHaveLength(69);

    for (const legacyId of ['default', 'grid', 'striped', 'corporate-blue', 'minimal']) {
      expect(presets.some((p) => p.id === legacyId && typeof p.group === 'string')).toBe(true);
    }
    expect(presets.some((p) => p.id === 'univerNeutralHorizontalLines')).toBe(true);
    expect(presets.some((p) => p.id === 'univerNeutralSoftGrid')).toBe(true);
    expect(presets.some((p) => p.id === 'univerBlueHeaderAccent')).toBe(true);
    expect(presets.some((p) => p.id === 'univerPurpleDarkHeader')).toBe(true);

    // Extra palettes & style aliases resolve cleanly
    expect(resolvePdfTableThemePreset('univerCoralHorizontalLines')?.group).toBe('coral');
    expect(resolvePdfTableThemePreset('univerOrangeBandedRows')?.group).toBe('orange');
    expect(resolvePdfTableThemePreset('univerPrimarySoftGrid')?.group).toBe('primary');

    univer.dispose();
  });

  it('3. supports FPdf FBase inheritance, synchronous & awaited snapshot appendPdf, getMaterializedDocument, EMU helpers, and snapshot block JSON round-trip', async () => {
    expect(ptToEmu(1)).toBe(12700);
    expect(ptToEmu(72)).toBe(914400);
    expect(emuToPt(914400)).toBe(72);

    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    univer.registerPlugin(UniverPdfsExchangeClientPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdfA = univerAPI.createPdf({ id: 'pro-doc-a', name: 'Primary Doc' });
    expect(pdfA).toBeInstanceOf(FPdf);
    expect(pdfA).toBeInstanceOf(FBase);
    expect(typeof pdfA.dispose).toBe('function');
    expect(typeof pdfA.disposeWithMe).toBe('function');
    expect(
      typeof (FPdf.prototype as unknown as Record<string, unknown>).ensureNotDisposed
    ).toBe('function');

    pdfA.getPageByIndex(0)!.insertTextBox({ text: 'Cover A', fontSize: 16, fill: '#174A7E' });

    const pdfB = univerAPI.createPdf({ id: 'pro-doc-b', name: 'Secondary Doc' });
    pdfB.getPageByIndex(0)!.insertParagraph({ text: 'Appended Paragraph B1', fontSize: 12 });
    pdfB.insertPage().insertList({
      text: 'Appended List B2',
      kind: PdfListKind.UNORDERED,
      preset: PdfListPresetId.UNORDERED_DISC,
    });
    const snapB = pdfB.save();

    // Synchronous snapshot `pdf.appendPdf(snapB)` (no `await`!) immediately updates `pdfA.getPages()`
    const syncAppended = pdfA.appendPdf(snapB);
    expect(Array.isArray(syncAppended)).toBe(true);
    expect(syncAppended).toHaveLength(2);
    expect(pdfA.getPages()).toHaveLength(3);
    expect(pdfA.getPageByIndex(1)!.getParagraphs()[0].getText()).toBe('Appended Paragraph B1');

    // Awaited snapshot `await pdf.appendPdf(snapB)` also works seamlessly
    const awaitedAppended = await pdfA.appendPdf(snapB);
    expect(awaitedAppended).toHaveLength(2);
    expect(pdfA.getPages()).toHaveLength(5);

    // Materialized normalized `IPdfDocument`
    const matDoc = pdfA.getModel().getMaterializedDocument();
    expect(matDoc.objects).toBeDefined();
    expect(Object.keys(matDoc.objects!).length).toBeGreaterThanOrEqual(5);
    expect(Object.keys(matDoc.displayLists!)).toHaveLength(5);
    expect(Object.keys(matDoc.textStories!).length).toBeGreaterThanOrEqual(5);
    expect(matDoc.assets?.fonts).toBeDefined();
    expect(matDoc.styles?.text).toBeDefined();
    expect(pdfA.getDocument().objects).toBeDefined();

    // Snapshot block JSON exchange helpers round-trip
    const blockJson = await univerAPI.transformPdfDataToSnapshotJsonAsync(pdfA.save());
    expect(blockJson.unitId).toBe('pro-doc-a');
    expect(Object.keys(blockJson.blocks)).toHaveLength(5);
    const decodedSnap = await univerAPI.transformSnapshotJsonToPdfDataAsync(blockJson);
    expect(decodedSnap.id).toBe('pro-doc-a');
    expect(decodedSnap.document.pageOrder).toHaveLength(5);

    // Disposed unit returns `false` on sync snapshot `appendPdf`
    univerAPI.disposeUnit('pro-doc-b');
    expect(pdfB.appendPdf(snapB)).toBe(false);

    univer.dispose();
  });

  it('4. supports full Pro Facade parity across TextBox, Paragraph, List, Table/Cell, Annotation, Image, Divider, Transform, and FEnum', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // FEnum registrations
    expect(univerAPI.Enum.HorizontalAlign).toBe(HorizontalAlign);
    expect(univerAPI.Enum.ImageSourceType).toBe(ImageSourceType);
    expect(univerAPI.Enum.PdfObjectType).toEqual(PdfObjectType);
    expect(Object.keys(univerAPI.Enum.PdfAnnotationType).length).toBeGreaterThanOrEqual(17);
    expect(univerAPI.Enum.PdfAnnotationType.INK).toBe('ink');
    expect(univerAPI.Enum.PdfAnnotationType.FREE_TEXT).toBe('freeText');
    expect(univerAPI.Enum.PdfAnnotationType.FILE_ATTACHMENT).toBe('fileAttachment');
    expect(univerAPI.Enum.PdfAnnotationType.WIDGET).toBe('widget');
    expect(univerAPI.Enum.PdfListKind.UNORDERED).toBe('unordered');
    expect(univerAPI.Enum.PdfListPresetId.ORDERED_NUMBER_ALPHA).toBe('ordered-number-alpha');
    expect(univerAPI.Enum.PdfTextAnchor.START).toBe('start');
    expect(univerAPI.Enum.PdfTextAnchor.MIDDLE).toBe('middle');
    expect(univerAPI.Enum.PdfTextAnchor.END).toBe('end');

    const pdf = univerAPI.createPdf({ id: 'pro-elements-spec' });
    const page = pdf.getPageByIndex(0)!;

    // 1) FPdfTextBox: default START anchor, 2-arg range setTextStyle, 1-arg setTextStyle, rotation
    const tb = page.insertTextBox({
      text: 'Hello World Pro',
      left: 36,
      top: 36,
      width: 240,
      height: 32,
      fontSize: 14,
      fontFamily: 'Courier',
      fill: '#182433',
      rotation: 10,
    });
    expect(tb.getType()).toBe(PdfObjectType.TEXT);
    expect(tb.getTextAnchor()).toBe(PdfTextAnchor.START);
    expect(tb.getTransform()).toMatchObject({
      left: 36,
      top: 36,
      width: 240,
      height: 32,
      rotation: 10,
      angle: 10,
      flipX: false,
      flipY: false,
    });
    tb.setTransform({ left: 40, top: 40, width: 250, height: 34, rotation: 15, flipX: true, flipY: false });
    expect(tb.getTransform()).toMatchObject({ rotation: 15, angle: 15, flipX: true, flipY: false });

    tb.setTextStyle(
      { bold: true, underline: true, strikeout: true, fill: '#DC2626', charSpacing: 1.5 },
      { start: 0, end: 5 }
    ).setTextAnchor(PdfTextAnchor.MIDDLE);
    expect(tb.getTextAnchor()).toBe(PdfTextAnchor.MIDDLE);
    const runs = tb.getTextRuns();
    expect(runs).toHaveLength(2);
    expect(runs[0]).toMatchObject({
      text: 'Hello',
      bold: true,
      underline: true,
      strikeout: true,
      strikethrough: true,
      fill: '#DC2626',
      color: '#DC2626',
      charSpacing: 1.5,
      fontFamily: 'Courier',
    });
    expect(runs[1].text).toBe(' World Pro');

    // 2) FPdfParagraph: stable block IDs, textStyle on appendBlock/insertBlock, string blockId mutations
    const para = page.insertParagraph({
      text: 'Initial block',
      left: 40,
      top: 90,
      width: 300,
      height: 80,
      fontSize: 12,
      fill: '#334155',
      align: 'left',
      lineHeight: 1.5,
      indent: 12,
      spacingBefore: 4,
      spacingAfter: 6,
    });
    expect(para.getType()).toBe(PdfObjectType.PARAGRAPH);
    const initialBlockId = para.getBlocks()[0].id;
    expect(typeof initialBlockId).toBe('string');
    expect(para.getBlocks()[0].id).toBe(initialBlockId); // deterministic / stable across reads!

    para
      .appendBlock({
        text: 'Appended styled block',
        textStyle: { fontSize: 15, bold: true, fill: '#1D4ED8', underline: true },
      })
      .insertBlock(1, {
        text: 'Middle italic block',
        textStyle: { italic: true, charSpacing: 0.8 },
      });
    expect(para.getBlocks()).toHaveLength(3);
    para
      .setBlockText(initialBlockId, 'Updated initial block')
      .setBlockStyle(initialBlockId, { align: 'center', lineHeight: 1.6 });
    expect(para.getBlocks()[0].text).toBe('Updated initial block');
    expect(para.getBlocks()[0].style?.align).toBe('center');
    const middleId = para.getBlocks()[1].id;
    para.removeBlock(middleId);
    expect(para.getBlocks().map((b) => b.text)).toEqual([
      'Updated initial block',
      'Appended styled block',
    ]);

    // 3) FPdfList: UNORDERED + 12 presets + object insertItem + itemId mutations + hierarchy check
    const list = page.insertList({
      text: 'First bullet',
      kind: PdfListKind.UNORDERED,
      preset: PdfListPresetId.UNORDERED_DIAMOND,
      left: 40,
      top: 190,
      width: 280,
      height: 90,
      fontSize: 11,
      fill: '#0F172A',
    });
    expect(list.getKind()).toBe(PdfListKind.UNORDERED);
    expect(list.getPreset()).toBe(PdfListPresetId.UNORDERED_DIAMOND);
    expect(() => list.setStartNumber(2)).toThrow();

    list
      .insertItem(1, { text: 'Second bullet', level: 0, textStyle: { bold: true } })
      .insertItem(2, { text: 'Nested child', level: 0 })
      .insertItem(3, { text: 'Fourth bullet', level: 0 });
    const snapshots = list.getItemSnapshots();
    expect(snapshots).toHaveLength(4);
    expect(() => list.changeItemLevel(snapshots[0].id, 1)).toThrow(RangeError);
    list.changeItemLevel(snapshots[2].id, 1);
    expect(list.getItemLevel(snapshots[2].id)).toBe(1);
    list.setItemText(snapshots[1].id, 'Second bullet edited');
    list.removeItem(snapshots[3].id);
    expect(list.getItems()).toEqual(['First bullet', 'Second bullet edited', 'Nested child']);

    // 4) FPdfTable: unified grid + resize validation + cell borders/padding/fill null
    expect(() => page.insertTable({ rowCount: 0, columnCount: 2 })).toThrow(RangeError);
    expect(() => page.insertTable({ rowCount: 101, columnCount: 100 })).toThrow(RangeError);
    const tbl = page.insertTable({
      rowCount: 2,
      columnCount: 2,
      cellTexts: ['Header L', 'Header R', 'Val L', 'Val R'],
      left: 40,
      top: 300,
      width: 300,
      height: 70,
      theme: { styleId: 'univerBlueHeaderAccent', options: { firstRow: true, bandedRows: true } },
    });
    expect(tbl.getTheme()).toMatchObject({
      styleId: 'univerBlueHeaderAccent',
      options: { firstRow: true, bandedRows: true },
    });
    tbl.getCell(1, 0).setStyle({
      fill: { color: '#EFF6FF', opacity: 0.8 },
      fontColor: '#1E40AF',
      horizontalAlignment: HorizontalAlign.RIGHT,
      verticalAlign: PdfTableCellVerticalAlign.TOP,
      borders: {
        top: { color: '#1D4ED8', width: 1.5, style: 'solid' },
        bottom: { color: '#93C5FD', width: 1, style: 'dashed' },
      },
      padding: { top: 4, right: 8, bottom: 4, left: 8 },
    });
    expect(tbl.getCell(1, 0).getStyle().textAlign).toBe('right');
    tbl.getCell(1, 1).setStyle({ fill: null });
    expect(tbl.getCell(1, 1).getStyle().fill).toBeNull();

    // 5) FPdfDivider (`getType() === 'divider'`, `dash`), FPdfImage (`newImage(id)`), FPdfAnnotation (`ink` + `contents`)
    const div = page.insertDivider({
      left: 40,
      top: 390,
      width: 300,
      strokeColor: '#64748B',
      strokeWidth: 1.2,
      dash: [4, 2],
    });
    expect(div.getType()).toBe(PdfObjectType.DIVIDER);
    expect(div.getStroke().dash).toEqual([4, 2]);

    const img = page.insertImage(
      page.newImage().setSource(makeTinyPngDataUri()).setPosition(360, 40).setSize(60, 60).build()
    );
    const clonedImgInfo = page.newImage(img.getId()).setSize(80, 80).build();
    expect(clonedImgInfo.width).toBe(80);
    expect(clonedImgInfo.getSource()).toBe(makeTinyPngDataUri());

    const inkAnnot = page.insertAnnotation({
      annotationType: PdfAnnotationType.INK,
      left: 360,
      top: 130,
      width: 100,
      height: 50,
      contents: 'Handwritten check',
      ink: {
        paths: [
          [
            { x: 365, y: 155 },
            { x: 380, y: 170 },
            { x: 420, y: 135 },
          ],
        ],
        stroke: { color: '#16A34A', width: 2, opacity: 0.9 },
      },
    });
    expect(inkAnnot.getComment()).toBe('Handwritten check');
    expect(Array.isArray(inkAnnot.getInk())).toBe(true);
    expect(inkAnnot.getInk().paths).toHaveLength(1);
    expect(inkAnnot.getInk().stroke?.color).toBe('#16A34A');
    expect(() => inkAnnot.setStyle({ opacity: 1.5 })).toThrow(RangeError);
    inkAnnot.setStyle({ fill: { color: '#22C55E' }, stroke: { color: '#15803D', width: 2.5 }, opacity: 0.85 });
    expect(inkAnnot.getStyle()).toMatchObject({
      color: '#22C55E',
      opacity: 0.85,
      stroke: { color: '#15803D', width: 2.5 },
    });

    const exported = await pdf.exportPdf();
    expect(new TextDecoder('ascii').decode(exported.subarray(0, 5))).toBe('%PDF-');
    const doc = await PDFDocument.load(exported);
    expect(doc.getPageCount()).toBe(1);

    univer.dispose();
  });
});
