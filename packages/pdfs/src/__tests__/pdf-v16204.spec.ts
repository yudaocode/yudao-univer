import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFRef,
  PDFString,
  StandardFonts,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  extractNativeTextSpansFromPdfBytes,
  formatBatesNumber,
  mergePdfBytes,
  PdfElementType,
  splitPdfBytes,
  UniverPdfsPlugin,
} from '../index';

function asciiPdfHeader(bytes: Uint8Array): string {
  return String.fromCharCode(...bytes.subarray(0, 5));
}

describe('@yudaocode/univer-pdfs v1.6.204 editing, review annotations & document organization suite', () => {
  it('1. extracts base-PDF native text (Tj/TJ/Td/Tm, hex & literal strings), promotes in-place replacements, and runs atomic findAndReplaceText with full Undo/Redo', async () => {
    // Build a 2-page base PDF exercising both pdf-lib StandardFont hex Tj and raw literal (...) / [...] TJ operators
    const srcDoc = await PDFDocument.create();
    const helv = await srcDoc.embedFont(StandardFonts.Helvetica);

    const p1 = srcDoc.addPage([595.28, 841.89]);
    p1.drawText('Contract Title: Enterprise Cloud SLA', { x: 48, y: 770, size: 16, font: helv });
    p1.drawText('Customer: ACME Global Corp', { x: 48, y: 736, size: 12, font: helv });

    // Append raw content-stream operators with literal (...) Tj and kerning array [...] TJ
    const fontKey = p1.node.newFontDictionary('FTestLit', helv.ref);
    const rawStreamOps = [
      'q',
      'BT',
      `/${fontKey.decodeText()} 11 Tf`,
      '1 0 0 1 48 700 Tm',
      '(Reference Code: REF\\(2026\\)-7788) Tj',
      '0 -24 Td',
      '[(Order ) -220 (SO-2026-100)] TJ',
      'ET',
      'Q',
    ].join('\n');
    const rawStreamRef = srcDoc.context.register(
      srcDoc.context.flateStream(new TextEncoder().encode(rawStreamOps))
    );
    p1.node.addContentStream(rawStreamRef);

    const p2 = srcDoc.addPage([595.28, 841.89]);
    p2.drawText('Status: DRAFT', { x: 60, y: 760, size: 14, font: helv });
    p2.drawText('Counterparty: ACME Global Corp', { x: 60, y: 724, size: 12, font: helv });

    const basePdfBytes = await srcDoc.save();
    expect(asciiPdfHeader(basePdfBytes)).toBe('%PDF-');

    const extractedByPage = await extractNativeTextSpansFromPdfBytes(basePdfBytes, ['p-one', 'p-two']);
    expect(extractedByPage['p-one'].map((s) => s.text)).toEqual(
      expect.arrayContaining([
        'Contract Title: Enterprise Cloud SLA',
        'Customer: ACME Global Corp',
        'Reference Code: REF(2026)-7788',
        'Order SO-2026-100',
      ])
    );
    expect(extractedByPage['p-two'].map((s) => s.text)).toEqual(
      expect.arrayContaining(['Status: DRAFT', 'Counterparty: ACME Global Corp'])
    );

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const pdf = univerAPI.createPdf({ name: 'Native Text Promotion Spec' });

    const loadedSpans = await pdf.loadBasePdfWithNativeText(basePdfBytes);
    expect(loadedSpans.length).toBeGreaterThanOrEqual(6);
    expect(pdf.getDocument().pageOrder).toHaveLength(2);

    const page2Id = pdf.getDocument().pageOrder[1];
    const draftSpan = pdf.getNativeTextSpans(page2Id).find((s) => s.text === 'Status: DRAFT')!;
    expect(draftSpan).toBeDefined();

    // Promote & replace native span in-place
    const promotedElId = pdf.replaceNativeText(draftSpan.id, 'Status: APPROVED FINAL', {
      color: '#047857',
      fontWeight: 'bold',
    });
    expect(promotedElId).toBeTruthy();

    // Native span is now suppressed and promoted TEXT element matches exact coordinates with whiteout background
    expect(pdf.getNativeTextSpans(page2Id).some((s) => s.text === 'Status: DRAFT')).toBe(false);
    const promotedEl = pdf.save().editState.elementsByPage[page2Id][promotedElId!] as any;
    expect(promotedEl.type).toBe(PdfElementType.TEXT);
    expect(promotedEl.content).toBe('Status: APPROVED FINAL');
    expect(promotedEl.style.backgroundColor).toBe('#ffffff');
    expect(promotedEl.transform).toMatchObject({
      left: draftSpan.left,
      top: draftSpan.top,
      width: draftSpan.width,
      height: draftSpan.height,
    });

    // Undo restores native span and removes promoted overlay element
    await univerAPI.undo();
    expect(pdf.getNativeTextSpans(page2Id).some((s) => s.text === 'Status: DRAFT')).toBe(true);
    expect(pdf.save().editState.elementsByPage[page2Id][promotedElId!]).toBeUndefined();

    // Redo re-applies suppression and promoted overlay element
    await univerAPI.redo();
    expect(pdf.getNativeTextSpans(page2Id).some((s) => s.text === 'Status: DRAFT')).toBe(false);
    expect(pdf.save().editState.elementsByPage[page2Id][promotedElId!].type).toBe(PdfElementType.TEXT);

    // Add an overlay TEXT element and run atomic findAndReplaceText across BOTH overlay TEXT & native spans
    const page1Id = pdf.getDocument().pageOrder[0];
    pdf.addElement(
      PdfElementType.TEXT,
      {
        content: 'Billing Entity: ACME Global Corp ($100)',
        transform: { left: 48, top: 220, width: 320, height: 24 },
      },
      page1Id
    );

    const replacedCount = pdf.findAndReplaceText('ACME Global Corp', 'Starlight Holdings ($500)', {
      matchCase: true,
      includeNativeText: true,
    });
    // 1 overlay TEXT on page 1 + 1 native span on page 1 + 1 native span on page 2 = 3 replacements!
    expect(replacedCount).toBe(3);
    expect(pdf.getNativeTextSpans().some((s) => s.text.includes('ACME Global Corp'))).toBe(false);

    // Single Undo reverts all 3 replacements atomically
    await univerAPI.undo();
    expect(pdf.getNativeTextSpans().filter((s) => s.text.includes('ACME Global Corp'))).toHaveLength(2);

    // Redo re-applies all 3 replacements
    await univerAPI.redo();

    // Export PDF and verify suppressed native text is gone while promoted text is cleanly searchable
    const exportedBytes = await pdf.exportPdf();
    expect(asciiPdfHeader(exportedBytes)).toBe('%PDF-');
    const reExtracted = await extractNativeTextSpansFromPdfBytes(exportedBytes);
    const flatTexts = Object.values(reExtracted)
      .flat()
      .map((s) => s.text)
      .join(' | ');

    expect(flatTexts).toContain('Status: APPROVED FINAL');
    expect(flatTexts).toContain('Starlight Holdings ($500)');
    expect(flatTexts).not.toContain('Status: DRAFT');
    expect(flatTexts).not.toContain('ACME Global Corp');

    univer.dispose();
  });

  it('2. supports review annotations (highlight, underline, strikeout, squiggly, stickyNote), threaded replies, workflow status, and permanent redaction text stripping', async () => {
    // Prepare base PDF with sensitive native text + public native text
    const baseDoc = await PDFDocument.create();
    const helv = await baseDoc.embedFont(StandardFonts.Helvetica);
    const bp = baseDoc.addPage([595.28, 841.89]);
    bp.drawText('Public Summary: Annual Financial Audit Pass', { x: 45, y: 780, size: 13, font: helv });
    bp.drawText('SSN-SECRET-987-65-4321', { x: 45, y: 720, size: 12, font: helv });
    const baseBytes = await baseDoc.save();

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const pdf = univerAPI.createPdf({ name: 'Review & Redaction Suite' });

    await pdf.loadBasePdfWithNativeText(baseBytes);
    const pageId = pdf.getDocument().pageOrder[0];

    // Add an overlay TEXT element containing sensitive card digits
    pdf.addElement(
      PdfElementType.TEXT,
      {
        content: 'CARD-SECRET-6222-8888-9999',
        transform: { left: 45, top: 200, width: 220, height: 22 },
      },
      pageId
    );

    // Insert all 5 annotation types
    const hlId = pdf.insertAnnotation(pageId, {
      annotationType: 'highlight',
      color: '#facc15',
      author: 'Auditor Lin',
      comment: 'Key revenue recognition statement',
      left: 45,
      top: 48,
      width: 260,
      height: 20,
    });
    const ulId = pdf.insertAnnotation(pageId, {
      annotationType: 'underline',
      color: '#ef4444',
      left: 45,
      top: 76,
      width: 180,
      height: 16,
    });
    const stId = pdf.insertAnnotation(pageId, {
      annotationType: 'strikeout',
      color: '#dc2626',
      left: 45,
      top: 98,
      width: 180,
      height: 16,
    });
    const sqId = pdf.insertAnnotation(pageId, {
      annotationType: 'squiggly',
      color: '#f97316',
      left: 45,
      top: 120,
      width: 180,
      height: 16,
    });
    const noteId = pdf.insertAnnotation(pageId, {
      annotationType: 'stickyNote',
      color: '#2C53F1',
      author: 'Lead Counsel',
      comment: 'Please confirm PII redaction before external filing.',
      left: 340,
      top: 48,
      width: 28,
      height: 28,
    });

    expect(hlId && ulId && stId && sqId && noteId).toBeTruthy();
    expect(pdf.getAnnotations(pageId)).toHaveLength(5);

    const r1 = pdf.addAnnotationReply(pageId, noteId!, {
      author: 'Compliance Officer',
      content: 'Redaction applied to SSN and card fields.',
    });
    const r2 = pdf.addAnnotationReply(pageId, noteId!, {
      author: 'Lead Counsel',
      content: 'Confirmed and approved.',
    });
    expect(r1?.id).toBeTruthy();
    expect(r2?.id).toBeTruthy();
    expect(pdf.setAnnotationStatus(pageId, noteId!, 'accepted')).toBe(true);

    let noteAnnot = pdf.getAnnotations(pageId).find((a) => a.id === noteId)!;
    expect(noteAnnot.status).toBe('accepted');
    expect(noteAnnot.replies).toHaveLength(2);

    // Verify Undo/Redo on annotation status & reply
    await univerAPI.undo();
    noteAnnot = pdf.getAnnotations(pageId).find((a) => a.id === noteId)!;
    expect(noteAnnot.status).toBe('open');
    await univerAPI.redo();
    expect(pdf.getAnnotations(pageId).find((a) => a.id === noteId)!.status).toBe('accepted');

    // Insert permanent REDACTION over both the native SSN span and the overlay CARD element
    const ssnSpan = pdf.getNativeTextSpans(pageId).find((s) => s.text.includes('SSN-SECRET'))!;
    expect(ssnSpan).toBeDefined();

    const red1 = pdf.insertRedaction(
      pageId,
      {
        left: ssnSpan.left - 2,
        top: ssnSpan.top - 2,
        width: ssnSpan.width + 12,
        height: ssnSpan.height + 6,
      },
      '[REDACTED-SSN]'
    );
    const red2 = pdf.insertRedaction(
      pageId,
      { left: 40, top: 196, width: 240, height: 28 },
      '[REDACTED-CARD]'
    );
    expect(red1 && red2).toBeTruthy();

    const exportedBytes = await pdf.exportPdf();
    expect(asciiPdfHeader(exportedBytes)).toBe('%PDF-');

    const loaded = await PDFDocument.load(exportedBytes);
    const annotsArr = loaded.getPage(0).node.Annots();
    expect(annotsArr).toBeInstanceOf(PDFArray);
    expect(annotsArr!.size()).toBe(5);

    const subtypes: string[] = [];
    let foundThreadText = '';
    for (let i = 0; i < annotsArr!.size(); i++) {
      const dict = loaded.context.lookupMaybe(annotsArr!.get(i), PDFDict)!;
      const st = dict.get(PDFName.of('Subtype'));
      if (st instanceof PDFName) subtypes.push(st.decodeText());
      const contents = dict.get(PDFName.of('Contents'));
      if (contents instanceof PDFHexString || contents instanceof PDFString) {
        const txt = contents.decodeText();
        if (txt.includes('ACCEPTED')) foundThreadText = txt;
      }
    }
    expect(subtypes).toEqual(['Highlight', 'Underline', 'StrikeOut', 'Squiggly', 'Text']);
    expect(foundThreadText).toContain('[ACCEPTED] Please confirm PII redaction');
    expect(foundThreadText).toContain('[Compliance Officer] Redaction applied');

    // Verify redacted secrets are 100% stripped from exported PDF content streams!
    const postRedactSpans = await extractNativeTextSpansFromPdfBytes(exportedBytes);
    const postTextJoined = Object.values(postRedactSpans)
      .flat()
      .map((s) => s.text)
      .join(' | ');
    expect(postTextJoined).toContain('Public Summary: Annual Financial Audit Pass');
    expect(postTextJoined).toContain('[REDACTED-SSN]');
    expect(postTextJoined).toContain('[REDACTED-CARD]');
    expect(postTextJoined).not.toContain('987-65-4321');
    expect(postTextJoined).not.toContain('SSN-SECRET');
    expect(postTextJoined).not.toContain('6222-8888-9999');
    expect(postTextJoined).not.toContain('CARD-SECRET');

    univer.dispose();
  });

  it('3. rotates, crops, and reorders pages with Undo/Redo, exports page ranges, and splits & merges multi-PDF binaries', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Page Org & Split/Merge' });
    pdf.addPage({ title: 'Page 2' });
    pdf.addPage({ title: 'Page 3' });

    const [p1, p2, p3] = pdf.getDocument().pageOrder;
    pdf.addElement(PdfElementType.TEXT, { content: 'Content P1', transform: { left: 50, top: 60, width: 150, height: 24 } }, p1);
    pdf.addElement(PdfElementType.TEXT, { content: 'Content P2', transform: { left: 50, top: 60, width: 150, height: 24 } }, p2);
    pdf.addElement(PdfElementType.TEXT, { content: 'Content P3', transform: { left: 50, top: 60, width: 150, height: 24 } }, p3);

    expect(pdf.rotatePage(p1, 90)).toBe(true);
    expect(pdf.rotatePage(p2, 180)).toBe(true);
    expect(pdf.setPageCropBox(p2, { left: 24, top: 36, width: 500, height: 720 })).toBe(true);
    expect(pdf.reorderPages([p3, p1, p2])).toBe(true);
    // Invalid page order is safely rejected
    expect(pdf.reorderPages([p1])).toBe(false);

    expect(pdf.getDocument().pageOrder).toEqual([p3, p1, p2]);

    // Undo reorder -> restores [p1, p2, p3]
    await univerAPI.undo();
    expect(pdf.getDocument().pageOrder).toEqual([p1, p2, p3]);
    // Undo cropBox -> clears cropBox on p2
    await univerAPI.undo();
    expect(pdf.getDocument().pages[p2].cropBox).toBeUndefined();
    // Redo cropBox & reorder
    await univerAPI.redo();
    await univerAPI.redo();
    expect(pdf.getDocument().pageOrder).toEqual([p3, p1, p2]);
    expect(pdf.getDocument().pages[p2].cropBox).toEqual({ left: 24, top: 36, width: 500, height: 720 });

    const fullBytes = await pdf.exportPdf();
    expect(asciiPdfHeader(fullBytes)).toBe('%PDF-');
    const fullDoc = await PDFDocument.load(fullBytes);
    expect(fullDoc.getPageCount()).toBe(3);

    // Order is [p3 (0°), p1 (90°), p2 (180° + cropBox)]
    expect(fullDoc.getPage(0).getRotation().angle).toBe(0);
    expect(fullDoc.getPage(1).getRotation().angle).toBe(90);
    expect(fullDoc.getPage(2).getRotation().angle).toBe(180);

    const p2Crop = fullDoc.getPage(2).getCropBox();
    expect(p2Crop.x).toBeCloseTo(24, 1);
    expect(p2Crop.width).toBeCloseTo(500, 1);
    expect(p2Crop.height).toBeCloseTo(720, 1);

    // Split into [1..1] and [2..3]
    const parts = await splitPdfBytes(fullBytes, [
      { startPage: 1, endPage: 1 },
      { startPage: 2, endPage: 3 },
    ]);
    expect(parts).toHaveLength(2);
    expect((await PDFDocument.load(parts[0])).getPageCount()).toBe(1);
    const secondPartDoc = await PDFDocument.load(parts[1]);
    expect(secondPartDoc.getPageCount()).toBe(2);
    expect(secondPartDoc.getPage(0).getRotation().angle).toBe(90);
    expect(secondPartDoc.getPage(1).getRotation().angle).toBe(180);

    // Facade exportPageRangePdfBytes(2, 3)
    const rangeBytes = await pdf.exportPageRangePdfBytes(2, 3);
    expect((await PDFDocument.load(rangeBytes)).getPageCount()).toBe(2);

    // Merge parts back together
    const mergedBytes = await mergePdfBytes([parts[0], parts[1], rangeBytes]);
    expect(asciiPdfHeader(mergedBytes)).toBe('%PDF-');
    const mergedDoc = await PDFDocument.load(mergedBytes);
    expect(mergedDoc.getPageCount()).toBe(5);

    univer.dispose();
  });

  it('4. emits navigable PDF /Outlines bookmark trees, clickable /Subtype /Link URI & internal destinations, and Bates legal numbering', async () => {
    expect(
      formatBatesNumber({ enabled: true, prefix: 'YD-DOC-', startNumber: 1, digits: 6 }, 0)
    ).toBe('YD-DOC-000001');
    expect(
      formatBatesNumber({ enabled: true, prefix: 'YD-DOC-', suffix: '-CONF', startNumber: 42, digits: 5 }, 2)
    ).toBe('YD-DOC-00044-CONF');

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Outlines Links & Bates' });
    pdf.addPage({ title: 'Terms' });
    pdf.addPage({ title: 'Appendix' });
    const [p1, p2, p3] = pdf.getDocument().pageOrder;

    // 1. Add clickable external URI hyperlink & internal page destination link on Page 1
    pdf.addElement(
      PdfElementType.TEXT,
      {
        content: 'Visit Enterprise Portal',
        linkUrl: 'https://univer.ai/enterprise',
        transform: { left: 48, top: 80, width: 180, height: 24 },
      },
      p1
    );
    pdf.addElement(
      PdfElementType.SHAPE,
      {
        shapeType: 'rect',
        fillColor: '#F3F5FF',
        strokeColor: '#2C53F1',
        linkPageIndex: 2,
        transform: { left: 48, top: 120, width: 140, height: 28 },
      } as any,
      p1
    );
    pdf.addElement(PdfElementType.TEXT, { content: 'Section 2 Body', transform: { left: 48, top: 80, width: 160, height: 24 } }, p2);
    pdf.addElement(PdfElementType.TEXT, { content: 'Appendix Exhibit A', transform: { left: 48, top: 80, width: 160, height: 24 } }, p3);

    // 2. Configure multi-level PDF /Outlines tree with Undo/Redo
    const bookmarks = [
      {
        id: 'bm-1',
        title: '1. Overview & Portal',
        pageIndex: 0,
        topOffsetPt: 40,
        children: [
          {
            id: 'bm-1-1',
            title: '1.1 Scope & Definitions',
            pageIndex: 0,
            topOffsetPt: 120,
          },
        ],
      },
      {
        id: 'bm-2',
        title: '2. Commercial Terms',
        pageIndex: 1,
      },
      {
        id: 'bm-3',
        title: '3. Appendix Exhibit A',
        pageIndex: 2,
      },
    ];
    expect(pdf.setBookmarks(bookmarks)).toBe(true);
    expect(pdf.getBookmarks()).toHaveLength(3);

    await univerAPI.undo();
    expect(pdf.getBookmarks()).toEqual([]);
    await univerAPI.redo();
    expect(pdf.getBookmarks()).toHaveLength(3);

    // 3. Configure Bates Legal Numbering
    expect(
      pdf.setBatesConfig({
        enabled: true,
        prefix: 'YD-DOC-',
        startNumber: 1,
        digits: 6,
        position: 'topRight',
      })
    ).toBe(true);

    const pdfBytes = await pdf.exportPdf();
    expect(asciiPdfHeader(pdfBytes)).toBe('%PDF-');

    const doc = await PDFDocument.load(pdfBytes);
    expect(doc.getPageCount()).toBe(3);

    // Verify Catalog /Outlines structure
    const outlinesRef = doc.catalog.get(PDFName.of('Outlines'));
    expect(outlinesRef).toBeInstanceOf(PDFRef);
    const outlinesDict = doc.context.lookup(outlinesRef, PDFDict);
    expect((outlinesDict.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('Outlines');
    expect((outlinesDict.get(PDFName.of('Count')) as PDFNumber).asNumber()).toBe(4);

    const firstItemDict = doc.context.lookup(outlinesDict.get(PDFName.of('First')), PDFDict);
    expect((firstItemDict.get(PDFName.of('Title')) as PDFHexString).decodeText()).toBe('1. Overview & Portal');
    expect(firstItemDict.get(PDFName.of('First'))).toBeInstanceOf(PDFRef);
    const childItemDict = doc.context.lookup(firstItemDict.get(PDFName.of('First')), PDFDict);
    expect((childItemDict.get(PDFName.of('Title')) as PDFHexString).decodeText()).toBe('1.1 Scope & Definitions');

    const lastItemDict = doc.context.lookup(outlinesDict.get(PDFName.of('Last')), PDFDict);
    expect((lastItemDict.get(PDFName.of('Title')) as PDFHexString).decodeText()).toBe('3. Appendix Exhibit A');
    const lastDest = doc.context.lookup(lastItemDict.get(PDFName.of('Dest')), PDFArray);
    expect(lastDest.get(0)).toEqual(doc.getPage(2).ref);

    // Verify /Annot /Subtype /Link on Page 1 (both URI action and internal page Dest)
    const p1Annots = doc.getPage(0).node.Annots()!;
    expect(p1Annots).toBeInstanceOf(PDFArray);
    expect(p1Annots.size()).toBe(2);

    const linkDict0 = doc.context.lookup(p1Annots.get(0), PDFDict);
    expect((linkDict0.get(PDFName.of('Subtype')) as PDFName).decodeText()).toBe('Link');
    const actionDict = doc.context.lookup(linkDict0.get(PDFName.of('A')), PDFDict);
    expect((actionDict.get(PDFName.of('S')) as PDFName).decodeText()).toBe('URI');
    expect((actionDict.get(PDFName.of('URI')) as PDFString).decodeText()).toBe('https://univer.ai/enterprise');

    const linkDict1 = doc.context.lookup(p1Annots.get(1), PDFDict);
    expect((linkDict1.get(PDFName.of('Subtype')) as PDFName).decodeText()).toBe('Link');
    const linkDest = doc.context.lookup(linkDict1.get(PDFName.of('Dest')), PDFArray);
    expect(linkDest.get(0)).toEqual(doc.getPage(2).ref);
    expect((linkDest.get(1) as PDFName).decodeText()).toBe('XYZ');

    // Verify Bates Legal Numbering stamped sequentially across all 3 exported pages
    const pageSpans = await extractNativeTextSpansFromPdfBytes(pdfBytes, ['out-1', 'out-2', 'out-3']);
    expect(pageSpans['out-1'].map((s) => s.text)).toContain('YD-DOC-000001');
    expect(pageSpans['out-2'].map((s) => s.text)).toContain('YD-DOC-000002');
    expect(pageSpans['out-3'].map((s) => s.text)).toContain('YD-DOC-000003');

    univer.dispose();
  });
});
