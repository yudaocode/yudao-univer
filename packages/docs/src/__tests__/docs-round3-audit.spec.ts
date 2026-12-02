import { CommandType, CustomRangeType, ICommandService, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { DocSelectionManagerService, UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  computeToggledMultiOptionValue,
  exportDocHtmlString,
  exportDocToMarkdown,
  exportDocToPdfBytes,
  exportDocxBytes,
  extractDocCatalogTree,
  findAndReplaceDocTextInSnapshot,
  getDocumentStats,
  getMultiOptionHitIndexAtOffset,
  getMultiOptionSpansForSdtControl,
  getReadabilityStatistics,
  IDocExtensionRegistryService,
  IDocSdtService,
  importHtmlToDocData,
  importMarkdownToDocData,
  inflateRawSync,
  isEditBlockedByTitleLock,
  listDocCommentsFromSnapshot,
  listDocHyperlinks,
  mergeDocTableCellsInSnapshot,
  parseDocxBytesWithReport,
  setDocTableCellPropertiesInSnapshot,
  UniverDocsExtPlugin,
} from '../index';

function createRound3TestHost() {
  const univer = new Univer();
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function readZipTextEntries(zipBytes: Uint8Array): Map<string, string> {
  const out = new Map<string, string>();
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const dec = new TextDecoder();
  let eocd = -1;
  for (let i = zipBytes.length - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return out;
  const count = view.getUint16(eocd + 10, true);
  let cd = view.getUint32(eocd + 16, true);
  for (let idx = 0; idx < count; idx++) {
    if (view.getUint32(cd, true) !== 0x02014b50) break;
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lho = view.getUint32(cd + 42, true);
    const name = dec.decode(zipBytes.subarray(cd + 46, cd + 46 + nameLen));
    const lhNameLen = view.getUint16(lho + 26, true);
    const lhExtraLen = view.getUint16(lho + 28, true);
    const dataStart = lho + 30 + lhNameLen + lhExtraLen;
    const slice = zipBytes.subarray(dataStart, dataStart + compSize);
    const raw = method === 8 ? inflateRawSync(slice) : slice;
    if (name.endsWith('.xml') || name.endsWith('.rels') || name.endsWith('.json')) {
      out.set(name, dec.decode(raw));
    }
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

describe('@yudaocode/univer-docs Round 3 Deep Audit (All 11 Capabilities)', () => {
  it('1) Hyperlinks full-lifecycle: Facade CRUD, .docx r:id/w:anchor round-trip, HTML XSS sanitization & Vector PDF /Subtype /Link /Annots', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Hyperlink Audit',
        paragraphs: [
          { segments: ['访问官网文档或跳转付款条款'] },
          { segments: ['第五条 付款结算条款正文'] },
        ],
      })
    );

    // Bookmark on paragraph 2
    doc.insertBookmark({ name: 'clause_pay', startOffset: 14, endOffset: 20 });

    // Wrap "官网文档" (`[2, 6)`) as external link & "付款条款" (`[9, 13)`) as internal `#clause_pay` anchor
    const extId = doc.insertHyperlink({
      url: 'https://univer.ai/docs',
      tooltip: '官方文档',
      startOffset: 2,
      endOffset: 6,
    });
    const intId = doc.insertHyperlink({
      url: '#clause_pay',
      startOffset: 9,
      endOffset: 13,
    });
    // Unsafe `javascript:` scheme must be sanitized to `about:blank`
    const unsafeId = doc.insertHyperlink({
      url: 'javascript:alert(1)',
      text: '危险链接',
      startOffset: 13,
      endOffset: 13,
    });

    expect(extId).toBeTruthy();
    expect(intId).toBeTruthy();
    expect(unsafeId).toBeTruthy();

    const links = doc.getHyperlinks();
    expect(links).toHaveLength(3);
    expect(links[0]).toMatchObject({
      url: 'https://univer.ai/docs',
      text: '官网文档',
      isInternalAnchor: false,
    });
    expect(links[1]).toMatchObject({
      url: '#clause_pay',
      text: '付款条款',
      isInternalAnchor: true,
      anchor: 'clause_pay',
    });
    expect(links[2]).toMatchObject({
      url: 'about:blank',
      text: '危险链接',
    });

    // HTML export wraps links in `<a>` and never emits `javascript:`
    const html = await doc.exportHtml();
    expect(html).toContain('href="https://univer.ai/docs"');
    expect(html).toContain('target="_blank" rel="noopener noreferrer"');
    expect(html).toContain('href="#clause_pay"');
    expect(html).not.toContain('javascript:');

    // Vector PDF export emits `/Subtype /Link` `/Annots` with `/URI` and internal `/Dest`
    const pdfBytes = await doc.exportPdf();
    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText).toContain('/Annots [');
    expect(pdfText).toContain('/Subtype /Link');
    expect(pdfText).toContain('/URI (https://univer.ai/docs)');
    expect(pdfText).toContain('/Dest [9 0 R /XYZ');

    // .docx export & import round-trip
    const docxBytes = await doc.exportDocx();
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries.get('word/document.xml')).toContain('<w:hyperlink r:id="rIdLink1"');
    expect(zipEntries.get('word/document.xml')).toContain('<w:hyperlink w:anchor="clause_pay"');
    expect(zipEntries.get('word/_rels/document.xml.rels')).toContain(
      'Target="https://univer.ai/docs" TargetMode="External"'
    );

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Links');
    const roundTripLinks = listDocHyperlinks(reimported.documentData);
    expect(roundTripLinks.map((l) => ({ url: l.url, text: l.text }))).toEqual([
      { url: 'https://univer.ai/docs', text: '官网文档' },
      { url: '#clause_pay', text: '付款条款' },
      { url: 'about:blank', text: '危险链接' },
    ]);

    // Update, Cancel (keep text), and Delete (remove range + text)
    expect(
      doc.updateHyperlink(extId!, { url: 'https://docs.univer.ai/guide', text: '指南中心' })
    ).toBe(true);
    expect(doc.getHyperlinks()[0]).toMatchObject({
      url: 'https://docs.univer.ai/guide',
      text: '指南中心',
    });

    expect(doc.cancelHyperlink(extId!)).toBe(true);
    expect(doc.getHyperlinks().some((l) => l.id === extId)).toBe(false);
    expect(doc.save().body?.dataStream).toContain('指南中心');

    expect(doc.deleteHyperlink(unsafeId!)).toBe(true);
    expect(doc.save().body?.dataStream).not.toContain('危险链接');

    univer.dispose();
  });

  it('2) .docx Comments (word/comments.xml, <w:commentRangeStart/End>, <w:commentReference>) bidirectional round-trip & Facade CRUD', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Comments Audit',
        paragraphs: [{ segments: ['违约金比例不得超过合同总额的百分之二十。'] }],
      })
    );

    const cmtId = doc.addComment({
      author: '李法务',
      initials: 'LF',
      content: '建议将违约金上限下调至百分之十',
      startOffset: 0,
      endOffset: 5,
    });
    expect(cmtId).toBeTruthy();

    const replyId = doc.replyComment(cmtId!, {
      author: '王总监',
      content: '已与业务方确认，同意调整',
    });
    expect(replyId).toBeTruthy();
    expect(doc.resolveComment(cmtId!, true)).toBe(true);
    expect(doc.locateComment(cmtId!)).toBe(true);
    expect(doc.locateComment('non_existent')).toBe(false);

    const comments = doc.getComments();
    expect(comments).toHaveLength(1);
    expect(comments[0]).toMatchObject({
      id: cmtId,
      author: '李法务',
      quoteText: '违约金比例',
      resolved: true,
    });
    expect(comments[0]!.replies).toHaveLength(1);
    expect(comments[0]!.replies[0]!.content).toBe('已与业务方确认，同意调整');

    // HTML & PDF export with `includeComments: true`
    const htmlWithComments = await doc.exportHtml(undefined, { includeComments: true });
    expect(htmlWithComments).toContain('yudao-doc-comments');
    expect(htmlWithComments).toContain('建议将违约金上限下调至百分之十');
    expect(htmlWithComments).toContain('已与业务方确认，同意调整');

    const pdfWithComments = await doc.exportPdf({ includeComments: true });
    const pdfStr = new TextDecoder('latin1').decode(pdfWithComments);
    expect(pdfStr).toContain('% CommentsSection');

    // .docx export & round-trip import
    const docxBytes = await doc.exportDocx();
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries.get('[Content_Types].xml')).toContain('/word/comments.xml');
    expect(zipEntries.get('word/_rels/document.xml.rels')).toContain('relationships/comments');
    expect(zipEntries.get('word/document.xml')).toContain('<w:commentRangeStart w:id="1"/>');
    expect(zipEntries.get('word/document.xml')).toContain('<w:commentRangeEnd w:id="1"/>');
    expect(zipEntries.get('word/document.xml')).toContain('<w:commentReference w:id="1"/>');
    expect(zipEntries.get('word/comments.xml')).toContain('w:author="李法务"');

    const importedReport = await parseDocxBytesWithReport(docxBytes, 'Comments Roundtrip');
    expect(
      importedReport.warnings.some((w) => w.code === 'UNSUPPORTED_COMMENT_TRACK')
    ).toBe(false);
    const importedComments = listDocCommentsFromSnapshot(importedReport.documentData);
    expect(importedComments).toHaveLength(1);
    expect(importedComments[0]).toMatchObject({
      author: '李法务',
      content: '建议将违约金上限下调至百分之十',
      quoteText: '违约金比例',
      resolved: true,
    });
    expect(importedComments[0]!.replies).toHaveLength(1);
    expect(
      importedReport.documentData.body?.customRanges?.some(
        (r) => r.rangeType === CustomRangeType.COMMENT
      )
    ).toBe(true);

    // Delete comment removes thread + range while keeping body text intact
    expect(doc.deleteComment(cmtId!)).toBe(true);
    expect(doc.getComments()).toHaveLength(0);
    expect(doc.save().body?.dataStream).toContain('违约金比例不得超过合同总额的百分之二十。');

    univer.dispose();
  });

  it('3) Merged table cells (rowSpan + colSpan) & per-cell <w:tcBorders> across Vector PDF, HTML (zero extra <td>) & .docx', async () => {
    let snap = buildStructuredDocData({
      title: 'Merged Table Audit',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_merge',
          repeatHeaderRow: false,
          columnWidthsPt: [150, 150, 150],
          rows: [
            ['合并主格', '被覆盖B1', '右侧C1'],
            ['被覆盖A2', '被覆盖B2', '右侧C2'],
            ['底部A3', '底部B3', '底部C3'],
          ],
        },
      ],
    });

    snap = mergeDocTableCellsInSnapshot(snap, 0, 0, 0, 1, 1)!;
    snap = setDocTableCellPropertiesInSnapshot(snap, 'tbl_merge', 0, 0, {
      verticalAlign: 'center',
      backgroundColor: '#F3F5FF',
      borders: {
        top: { style: 'double', widthPt: 2, color: '#2C53F1' },
        bottom: { style: 'dashed', widthPt: 1.5, color: '#DC2626' },
      },
    })!;

    // 1. HTML export: row 0 has 2 `<td>`, row 1 has 1 `<td>`, row 2 has 3 `<td>` (total 6 `<td>`, zero shadow cells!)
    const html = exportDocHtmlString(snap);
    const trMatches = html.match(/<tr>[\s\S]*?<\/tr>/g) ?? [];
    expect(trMatches).toHaveLength(3);
    expect(trMatches[0]!.match(/<td\b/g)?.length).toBe(2);
    expect(trMatches[0]).toContain('colspan="2"');
    expect(trMatches[0]).toContain('rowspan="2"');
    expect(trMatches[0]).toContain('2pt double #2C53F1');
    expect(trMatches[0]).toContain('1.5pt dashed #DC2626');
    expect(trMatches[1]!.match(/<td\b/g)?.length).toBe(1);
    expect(trMatches[2]!.match(/<td\b/g)?.length).toBe(3);

    // 2. Vector PDF export: master cell fill spans sum(rowHeights[0..1]) >= 44pt & emits custom dashed/double border ops
    const pdfBytes = exportDocToPdfBytes(snap);
    const pdfContent = new TextDecoder('latin1').decode(pdfBytes);
    const fillRectMatch = pdfContent.match(
      /0\.95 0\.96 1 rg\s+([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re f/
    );
    expect(fillRectMatch).toBeTruthy();
    const mergedPdfW = Number(fillRectMatch![3]);
    const mergedPdfH = Number(fillRectMatch![4]);
    expect(mergedPdfW).toBeGreaterThan(250);
    expect(mergedPdfH).toBeGreaterThanOrEqual(44);
    expect(pdfContent).toContain('[3 2] 0 d');

    // 3. .docx export & re-import preserves `<w:vMerge>`, `<w:gridSpan>`, and per-cell `<w:tcBorders>`
    const docxBytes = exportDocxBytes(snap);
    const zipEntries = readZipTextEntries(docxBytes);
    const docXml = zipEntries.get('word/document.xml')!;
    expect(docXml).toContain('<w:gridSpan w:val="2"/>');
    expect(docXml).toContain('<w:vMerge w:val="restart"/>');
    expect(docXml).toContain('<w:vMerge/>');
    expect(docXml).toContain('<w:top w:val="double" w:sz="16" w:space="0" w:color="2C53F1"/>');
    expect(docXml).toContain('<w:bottom w:val="dashed" w:sz="12" w:space="0" w:color="DC2626"/>');

    const { univer, univerAPI } = createRound3TestHost();
    const importedSnap = await univerAPI.importDocToSnapshotAsync(docxBytes);
    const importedDoc = univerAPI.createEnterpriseDoc(importedSnap);
    const liveTblId = importedDoc.getTables()[0]!.tableId;
    const cell00Props = importedDoc.getTableCellProperties(liveTblId, 0, 0);
    expect(cell00Props?.borders?.top).toMatchObject({
      style: 'double',
      widthPt: 2,
      color: '#2C53F1',
    });
    expect(cell00Props?.borders?.bottom).toMatchObject({
      style: 'dashed',
      widthPt: 1.5,
      color: '#DC2626',
    });

    univer.dispose();
  });

  it('4) Subscript & Superscript (ts.va = 2 | 3) across Facade, Vector PDF (0.68x + baseline shift), Markdown, HTML & .docx', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Script Audit',
        paragraphs: [
          {
            segments: [{ text: 'E=mc2 + H2O', style: { fs: 14 } }],
          },
        ],
      })
    );

    // 'E=mc2 + H2O' -> '2' at index 4..5 (superscript), '2' at index 9..10 (subscript)
    expect(doc.toggleSuperscript(4, 5)).toBe(true);
    expect(doc.toggleSubscript(9, 10)).toBe(true);

    const runs = doc.save().body?.textRuns ?? [];
    const supRun = runs.find((r) => r.st === 4 && r.ed === 5);
    const subRun = runs.find((r) => r.st === 9 && r.ed === 10);
    expect(supRun?.ts).toMatchObject({ fs: 14, va: 3 });
    expect(subRun?.ts).toMatchObject({ fs: 14, va: 2 });

    // HTML export emits semantic `<sup>` / `<sub>` WITHOUT dropping explicit `font-size:14pt`
    const html = await doc.exportHtml();
    expect(html).toContain('<sup style="font-size:14pt">2</sup>');
    expect(html).toContain('<sub style="font-size:14pt">2</sub>');

    // HTML importer parses `<sup>` / `<sub>` back into `va = 3` / `va = 2`
    const fromHtml = importHtmlToDocData(html, 'From HTML');
    expect(fromHtml.body?.textRuns?.some((r) => r.ts?.va === 3 && r.ts?.fs === 14)).toBe(true);
    expect(fromHtml.body?.textRuns?.some((r) => r.ts?.va === 2 && r.ts?.fs === 14)).toBe(true);

    // Markdown export & import round-trip
    const md = exportDocToMarkdown(doc.save());
    expect(md).toContain('E=mc<sup>2</sup> + H<sub>2</sub>O');
    const fromMd = importMarkdownToDocData(md, 'From MD');
    expect(fromMd.body?.textRuns?.some((r) => r.ts?.va === 3)).toBe(true);
    expect(fromMd.body?.textRuns?.some((r) => r.ts?.va === 2)).toBe(true);

    // Vector PDF export scales font size by 0.68 (`14 * 0.68 = 9.52`) and shifts baseline (`+5.04` / `-2.52`)
    const pdfStr = new TextDecoder('latin1').decode(await doc.exportPdf());
    expect(pdfStr).toContain('/F1 9.52 Tf');
    const normalTd = pdfStr.match(/\/F1 14 Tf [\d.]+ ([\d.]+) Td \(E=mc\) Tj/);
    const supTd = pdfStr.match(/\/F1 9\.52 Tf [\d.]+ ([\d.]+) Td \(2\) Tj/);
    expect(normalTd).toBeTruthy();
    expect(supTd).toBeTruthy();
    expect(Number(supTd![1]) - Number(normalTd![1])).toBeCloseTo(14 * 0.36, 1);

    // .docx round-trip
    const docxBytes = await doc.exportDocx();
    const fromDocx = (await parseDocxBytesWithReport(docxBytes)).documentData;
    expect(fromDocx.body?.textRuns?.some((r) => r.ts?.va === 3)).toBe(true);
    expect(fromDocx.body?.textRuns?.some((r) => r.ts?.va === 2)).toBe(true);

    // Toggling again turns superscript off
    expect(doc.toggleSuperscript(4, 5)).toBe(true);
    expect(doc.save().body?.textRuns?.find((r) => r.st === 4 && r.ed === 5)?.ts?.va).toBeUndefined();

    univer.dispose();
  });

  it('5) Host plugin extensibility registry: registerContextMenuList (when, childMenus, callback) & registerShortcutList', () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Extensibility Audit',
        paragraphs: [{ segments: ['选中条款触发宿主插件菜单'] }],
      })
    );

    const invoked: string[] = [];
    const menuDisp = doc.registerContextMenuList([
      {
        key: 'ai_polish',
        name: 'AI 润色选中文本',
        shortCut: 'Mod+Shift+P',
        when: (ctx) => ctx.editorHasSelection && !ctx.isReadonly,
        callback: (docApi, ctx) => {
          invoked.push(`${docApi.getId()}:${ctx.selectedText}`);
        },
      },
      { key: 'div_1', isDivider: true },
      {
        key: 'table_group',
        name: '表格工具',
        childMenus: [
          {
            key: 'table_sum',
            name: '自动求和',
            when: (ctx) => ctx.isInTable,
            callback: () => invoked.push('table_sum'),
          },
        ],
      },
    ]);

    const collapsedCtx = {
      isReadonly: false,
      mode: 'design' as const,
      editorHasSelection: false,
      selectedText: '',
      startOffset: 0,
      endOffset: 0,
      isInTable: false,
      activeSdtControl: null,
      zone: 'body' as const,
    };
    expect(doc.getContextMenuList(collapsedCtx).map((m) => m.key)).toEqual(['div_1']);

    const selectionInTableCtx = {
      ...collapsedCtx,
      editorHasSelection: true,
      selectedText: '选中条款',
      startOffset: 0,
      endOffset: 4,
      isInTable: true,
    };
    const visibleMenus = doc.getContextMenuList(selectionInTableCtx);
    expect(visibleMenus.map((m) => m.key)).toEqual(['ai_polish', 'div_1', 'table_group']);
    visibleMenus[0]!.callback!(doc, selectionInTableCtx);
    expect(invoked).toEqual([`${doc.getId()}:选中条款`]);

    // Shortcut registration & matching
    let shortcutCount = 0;
    const scDisp = doc.registerShortcutList([
      {
        key: 'k',
        mod: true,
        shift: true,
        when: (ctx) => !ctx.isReadonly,
        callback: () => {
          shortcutCount++;
        },
      },
    ]);

    const extService = univer.__getInjector().get(IDocExtensionRegistryService);
    const preventDefault = vi.fn();
    const matched = extService.matchAndExecuteShortcut(
      { key: 'K', metaKey: true, shiftKey: true, preventDefault },
      doc,
      selectionInTableCtx,
      true
    );
    expect(matched).toBe(true);
    expect(preventDefault).toHaveBeenCalledTimes(1);
    expect(shortcutCount).toBe(1);

    menuDisp.dispose();
    scDisp.dispose();
    expect(doc.getContextMenuList(selectionInTableCtx)).toHaveLength(0);

    univer.dispose();
  });

  it('6) 1-Click inline option hit-index toggle for radio & multi-option checkbox SDTs (respecting minChecked/maxChecked & cascade)', () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Multi-Option Hit Audit',
        paragraphs: [
          {
            segments: [
              '结算方式：',
              {
                sdt: {
                  id: 'sdt_pay_mode',
                  kind: 'radio',
                  alias: '结算方式',
                  tag: 'payMode',
                  options: [
                    { label: '一次性付款', value: 'once' },
                    { label: '分期付款', value: 'installment' },
                  ],
                },
                value: 'once',
              },
            ],
          },
          {
            segments: [
              '附加协议：',
              {
                sdt: {
                  id: 'sdt_addons',
                  kind: 'checkbox',
                  alias: '附加协议',
                  tag: 'addons',
                  minChecked: 1,
                  maxChecked: 2,
                  options: [
                    { label: '保密协议', value: 'nda' },
                    { label: '竞业限制', value: 'noncompete' },
                    { label: '知识产权', value: 'ip' },
                  ],
                },
                value: 'nda',
              },
            ],
          },
          {
            segments: [
              '分期说明：',
              {
                sdt: {
                  id: 'sdt_inst_note',
                  kind: 'text',
                  alias: '分期说明',
                  tag: 'instNote',
                },
                value: '',
              },
            ],
          },
        ],
      })
    );

    doc.addDocCascadeRule({
      id: 'rule_installment',
      conditionExpr: "payMode == 'installment'",
      targets: [{ controlId: 'sdt_inst_note', effects: { setValue: '首付50%+验收50%' } }],
      elseEffects: { setValue: '全款结算' },
    });

    // 1. Radio 1-click hit-index on option 1 ('分期付款')
    const radioCtrl = doc.getSdtControls().find((c) => c.id === 'sdt_pay_mode')!;
    const radioSpans = getMultiOptionSpansForSdtControl(radioCtrl);
    expect(radioSpans).toHaveLength(2);
    const clickOnInstallment = radioSpans[1]!.startIndex + 2;
    expect(getMultiOptionHitIndexAtOffset(doc.save(), 'sdt_pay_mode', clickOnInstallment)).toBe(1);
    const radioToggle = computeToggledMultiOptionValue(radioCtrl, 1);
    expect(radioToggle).toEqual({ allowed: true, value: 'installment' });
    expect(doc.updateSdtValue('sdt_pay_mode', radioToggle.value)).toBe(true);
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_inst_note')?.value).toBe(
      '首付50%+验收50%'
    );

    // 2. Multi-option checkbox: minChecked=1 blocks unchecking sole checked option 0 ('nda')
    const chkCtrl1 = doc.getSdtControls().find((c) => c.id === 'sdt_addons')!;
    const chkSpans1 = getMultiOptionSpansForSdtControl(chkCtrl1);
    expect(getMultiOptionHitIndexAtOffset(chkCtrl1, chkSpans1[0]!.startIndex + 1)).toBe(0);
    expect(computeToggledMultiOptionValue(chkCtrl1, 0)).toMatchObject({
      allowed: false,
      reason: 'minChecked',
    });

    // Toggle option 1 ('noncompete') ON -> 'nda,noncompete'
    const toggleOpt1 = computeToggledMultiOptionValue(chkCtrl1, 1);
    expect(toggleOpt1).toEqual({ allowed: true, value: 'nda,noncompete' });
    expect(doc.updateSdtValue('sdt_addons', toggleOpt1.value)).toBe(true);

    // maxChecked=2 blocks checking 3rd option 2 ('ip')
    const chkCtrl2 = doc.getSdtControls().find((c) => c.id === 'sdt_addons')!;
    expect(computeToggledMultiOptionValue(chkCtrl2, 2)).toMatchObject({
      allowed: false,
      reason: 'maxChecked',
    });

    univer.dispose();
  });

  it('7) Dual-layer watermark (watermarkLayer: front | behind) & rich styling in Vector PDF (/ExtGState + postOps), HTML & .docx', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Watermark Layer Audit',
        blocks: [
          {
            kind: 'table',
            rows: [[{ text: '深色底纹单元格', backgroundRgb: '#E2E8F0' }]],
          },
        ],
      })
    );

    doc.setPrintConfig({
      watermarkText: '绝密 {pageNo}/{pageCount}',
      watermarkLayer: 'front',
      watermarkColor: '#DC2626',
      watermarkOpacity: 0.35,
      watermarkFontSizePt: 24,
      watermarkRotationDeg: 35,
      watermarkRepeat: false,
    });

    const frontPdfStr = new TextDecoder('latin1').decode(await doc.exportPdf());
    expect(frontPdfStr).toContain('/ExtGState << /GSWm << /Type /ExtGState /ca 0.35 /CA 0.35 >> >>');
    expect(frontPdfStr).toContain('% WatermarkLayer:front');
    expect(frontPdfStr).toContain('/GSWm gs % TextWatermark opacity=0.35');
    // Verify `postOps` watermark appears AFTER table cell background fill (`re f`)
    const tableFillIdx = frontPdfStr.indexOf('re f');
    const wmLayerIdx = frontPdfStr.indexOf('% WatermarkLayer:front');
    expect(tableFillIdx).toBeGreaterThan(0);
    expect(wmLayerIdx).toBeGreaterThan(tableFillIdx);

    // Verify `{pageNo}/{pageCount}` interpolated (`1/1` in UTF-16BE hex `0031002F0031`)
    expect(frontPdfStr).toContain('0031002F0031');

    // Behind layer places watermark BEFORE table fill (`preOps`)
    const behindPdfStr = new TextDecoder('latin1').decode(
      await doc.exportPdf({ watermarkLayer: 'behind' })
    );
    expect(behindPdfStr.indexOf('% WatermarkLayer:behind')).toBeLessThan(
      behindPdfStr.indexOf('re f')
    );

    // HTML export syncs `z-index:50` for front layer
    const htmlFront = await doc.exportHtml();
    expect(htmlFront).toContain('data-watermark-layer="front"');
    expect(htmlFront).toContain('z-index:50');

    // .docx export emits `behindDoc="0"` in `word/header_wm.xml` and round-trips `watermarkLayer: 'front'`
    const docxBytes = await doc.exportDocx();
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries.get('word/header_wm.xml')).toContain('behindDoc="0"');
    const reimported = (await parseDocxBytesWithReport(docxBytes)).documentData;
    const reimportedDoc = univerAPI.createEnterpriseDoc(reimported);
    expect(reimportedDoc.getPrintConfig().watermarkLayer).toBe('front');

    univer.dispose();
  });

  it('8) Direct vector print (doc.print), nested getCatalogTree() with pageNo, and zero-width-free getDocumentStats + multi-checkbox required count', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Catalog & Stats Audit',
        paragraphs: [
          {
            segments: [{ text: '第一章 总则', style: { fs: 18, bl: 1 } }],
            paragraphStyle: { namedStyleType: 2 },
          },
          {
            segments: [{ text: '1.1 适用范围', style: { fs: 15, bl: 1 } }],
            paragraphStyle: { namedStyleType: 3 },
          },
          {
            segments: ['正文内容\u200B\u200C\u200D\uFEFF\uFFFC', { pageBreak: true }],
          },
          {
            segments: [{ text: '第二章 签署生效', style: { fs: 18, bl: 1 } }],
            paragraphStyle: { namedStyleType: 2 },
          },
          {
            segments: [
              {
                sdt: {
                  id: 'sdt_req_chk',
                  kind: 'checkbox',
                  alias: '必选承诺',
                  tag: 'commitments',
                  required: true,
                  options: [
                    { label: '合规承诺', value: 'compliance' },
                    { label: '保密承诺', value: 'privacy' },
                  ],
                },
                value: 'compliance',
              },
            ],
          },
        ],
      })
    );

    const tree = doc.getCatalogTree();
    expect(tree).toHaveLength(2);
    expect(tree[0]).toMatchObject({
      level: 1,
      title: '第一章 总则',
      pageNo: 1,
    });
    expect(tree[0]!.subCatalog).toHaveLength(1);
    expect(tree[0]!.subCatalog![0]).toMatchObject({
      level: 2,
      title: '1.1 适用范围',
      pageNo: 1,
    });
    expect(tree[1]).toMatchObject({
      level: 1,
      title: '第二章 签署生效',
      pageNo: 2,
    });
    expect(doc.locateCatalog(tree[1]!.id!)).toBe(true);
    expect(doc.locateCatalog('missing_catalog')).toBe(false);

    // Zero-width characters must NOT inflate charCount in `getDocumentStats` or `getReadabilityStatistics`
    const pureSnap = buildStructuredDocData({
      title: 'Zero Width Test',
      paragraphs: [{ segments: ['合同ABC\u200B\u200C\u200D\uFEFF\uFFFC'] }],
    });
    expect(getDocumentStats(pureSnap).charCount).toBe(5);
    expect(getReadabilityStatistics(pureSnap).charCount).toBe(5);

    // Multi-option checkbox with non-empty string value counts as filled required control
    const docStats = doc.getStats();
    expect(docStats.sdtRequiredCount).toBe(1);
    expect(docStats.sdtFilledRequiredCount).toBe(1);
    expect(docStats.completionRate).toBe(1);

    // Direct vector print returns `true` cleanly in headless environment
    expect(await doc.print()).toBe(true);

    univer.dispose();
  });

  it('9) Structured Title concept block (insertTitle, getTitleValue, lock guard) & lock/Track-Changes-aware findAndReplace', () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Title & FindReplace Audit',
        paragraphs: [
          { segments: ['甲方应向乙方支付首付款，甲方享有验收权。'] },
          {
            segments: [
              {
                sdt: {
                  id: 'sdt_locked_party',
                  kind: 'text',
                  alias: '锁定甲方',
                  tag: 'lockedParty',
                  lock: 'contentLocked',
                },
                value: '甲方锁定值',
              },
            ],
          },
        ],
      })
    );

    const titleId = doc.insertTitle({
      text: '第一条 甲方权利义务',
      level: 1,
      offset: 0,
      titleProperties: {
        conceptId: 'concept_party_a_title',
        deletable: false,
        disabled: true,
      },
    });
    expect(titleId).toBeTruthy();
    expect(doc.getTitleValue('concept_party_a_title')).toBe('第一条 甲方权利义务');
    expect(isEditBlockedByTitleLock(doc.save(), 2, 4, true)).toBe(true);

    // Command lock guard cancels interactive deletion inside disabled/non-deletable Title (`syncExecuteCommand` returns `false` on `CanceledError`)
    const injector = univer.__getInjector();
    const selService = injector.get(DocSelectionManagerService);
    const cmdService = injector.get(ICommandService);
    let deleteLeftRan = false;
    cmdService.registerCommand({
      id: 'doc.command.delete-left',
      type: CommandType.COMMAND,
      handler: () => {
        deleteLeftRan = true;
        return true;
      },
    });
    selService.__TEST_ONLY_setCurrentSelection({ unitId: doc.getId(), subUnitId: doc.getId() });
    selService.__TEST_ONLY_add([
      { startOffset: 2, endOffset: 4, collapsed: false, isActive: true } as any,
    ]);
    expect(cmdService.syncExecuteCommand('doc.command.delete-left', { unitId: doc.getId() })).toBe(
      false
    );
    expect(deleteLeftRan).toBe(false);

    // 1. `respectLocks: true` + `replaceIndex: 1` skips disabled Title & locked SDT, replacing only 2nd unlocked '甲方'
    const singleUnlocked = findAndReplaceDocTextInSnapshot(doc.save(), '甲方', '委托方', {
      respectLocks: true,
      replaceIndex: 1,
    });
    expect(singleUnlocked.count).toBe(1);
    expect(singleUnlocked.snapshot.body?.dataStream).toContain('第一条 甲方权利义务');
    expect(singleUnlocked.snapshot.body?.dataStream).toContain('甲方应向乙方支付首付款，委托方享有验收权。');
    expect(singleUnlocked.snapshot.body?.dataStream).toContain('甲方锁定值');

    // 2. Track-Changes-aware `findAndReplace`: records `delete` + `insert` revisions automatically!
    doc.setTrackChanges(true, '陈律师');
    const replacedCount = doc.findAndReplace('甲方', '发包方', { respectLocks: true });
    expect(replacedCount).toBe(2);
    const revisions = doc.getRevisions();
    expect(revisions.filter((r) => r.type === 'delete')).toHaveLength(2);
    expect(revisions.filter((r) => r.type === 'insert')).toHaveLength(2);

    // Accepting all revisions finalizes '发包方' while keeping locked Title & locked SDT untouched!
    expect(doc.acceptAllRevisions()).toBe(true);
    expect(doc.getTitleValue('concept_party_a_title')).toBe('第一条 甲方权利义务');
    expect(doc.save().body?.dataStream).toContain('发包方应向乙方支付首付款，发包方享有验收权。');
    expect(doc.save().body?.dataStream).toContain('甲方锁定值');

    // Unlock title via `setTitleProperties` and verify `doc.command.delete-left` is now allowed
    expect(
      doc.setTitleProperties('concept_party_a_title', { disabled: false, deletable: true })
    ).toBe(true);
    expect(isEditBlockedByTitleLock(doc.save(), 2, 4, true)).toBe(false);
    selService.__TEST_ONLY_setCurrentSelection({ unitId: doc.getId(), subUnitId: doc.getId() });
    selService.__TEST_ONLY_add([
      { startOffset: 2, endOffset: 4, collapsed: false, isActive: true } as any,
    ]);
    expect(cmdService.syncExecuteCommand('doc.command.delete-left', { unitId: doc.getId() })).toBe(
      true
    );
    expect(deleteLeftRan).toBe(true);

    univer.dispose();
  });

  it('10) Official async exchange facade methods & cancellable onBeforeSave / onSaved / onControlChange / onControlValueChange / onModeChange / onContentChange', async () => {
    const { univer, univerAPI } = createRound3TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        title: 'Async Exchange & Events',
        paragraphs: [
          {
            segments: [
              '签署方：',
              {
                sdt: {
                  id: 'sdt_signer',
                  kind: 'text',
                  alias: '签署方',
                  tag: 'signer',
                },
                value: '初始公司',
              },
            ],
          },
        ],
      })
    );

    const eventsLog: string[] = [];
    const subCtrl = doc.onControlChange((ev) => {
      eventsLog.push(`ctrl:${ev.controlId}`);
    });
    const subVal = doc.onControlValueChange((ev) => {
      eventsLog.push(`val:${ev.tag}:${String(ev.previousValue)}->${String(ev.value)}`);
    });
    const subMode = doc.onModeChange((ev) => {
      eventsLog.push(`mode:${ev.mode}`);
    });
    const subContent = doc.onContentChange(() => {
      eventsLog.push('content');
    });

    univer.__getInjector().get(IDocSdtService).setActiveControlId('sdt_signer');
    doc.updateSdtValue('sdt_signer', '远道科技');
    doc.setMode('form');
    doc.setMode('design');

    expect(eventsLog).toContain('ctrl:sdt_signer');
    expect(eventsLog).toContain('val:signer:初始公司->远道科技');
    expect(eventsLog).toContain('mode:form');
    expect(eventsLog).toContain('content');

    // Cancellable `onBeforeSave` + `onSaved`
    let adapterSaveCalls = 0;
    let savedEventCalls = 0;
    univerAPI.setDocIoAdapter({
      name: 'test-host',
      onSave: () => {
        adapterSaveCalls++;
      },
    });
    const subSaved = doc.onSaved(() => {
      savedEventCalls++;
    });
    const cancelHook = doc.onBeforeSave((ev) => {
      ev.cancel();
    });

    expect(await doc.saveToHost()).toBe(false);
    expect(adapterSaveCalls).toBe(0);
    expect(savedEventCalls).toBe(0);

    cancelHook.dispose();
    expect(await doc.saveToHost()).toBe(true);
    expect(adapterSaveCalls).toBe(1);
    expect(savedEventCalls).toBe(1);

    // Async exchange facade methods (`exportDocByUnitIdAsync`, `exportDocBySnapshotAsync`, `importDocToSnapshotAsync`, `importDocToUnitIdAsync`)
    const docxBytes = await univerAPI.exportDocByUnitIdAsync(doc.getId(), 'docx');
    expect(docxBytes).toBeInstanceOf(Uint8Array);
    expect(docxBytes!.byteLength).toBeGreaterThan(200);

    const snapFromBytes = await univerAPI.importDocToSnapshotAsync(docxBytes!, {
      format: 'docx',
      title: 'Imported Snapshot',
    });
    expect(snapFromBytes.body?.dataStream).toContain('远道科技');

    const mdBytes = await univerAPI.exportDocBySnapshotAsync(snapFromBytes, 'md');
    expect(new TextDecoder().decode(mdBytes)).toContain('远道科技');

    expect(
      await univerAPI.importDocToUnitIdAsync('custom-unit-round3', '# 异步导入标题\n\n异步正文段落', {
        format: 'md',
      })
    ).toBe(true);
    const createdUnitDoc = univerAPI.getEnterpriseDoc('custom-unit-round3');
    expect(createdUnitDoc).toBeTruthy();
    expect(createdUnitDoc!.save().body?.dataStream).toContain('异步导入标题');

    subCtrl.dispose();
    subVal.dispose();
    subMode.dispose();
    subContent.dispose();
    subSaved.dispose();
    univer.dispose();
  });
});
