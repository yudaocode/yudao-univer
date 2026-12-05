import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  ICommandService,
  type IDocumentBody,
  type IDocumentData,
  LocaleType,
  Tools,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { RichTextEditingMutation, UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  DOC_IO_CAPABILITY_FORMATS,
  DocIoService,
  DocTemplateProtocolError,
  exportDocToPdfBytes,
  exportDocxBytes,
  extractDocFieldInstruction,
  extractDocInlinePlaceholders,
  extractNativeTextSpansFromPdfBytes,
  fillDatasetIntoDocSnapshot,
  IDocIoService,
  IDocSdtService,
  INLINE_VALUE_TOKEN_RE,
  listDocTables,
  parseDocBindingKey,
  parseDocxBytesWithReport,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  ReplaceDocUnitSnapshotCommand,
  stripDocEditorChromeForView,
  summarizeDocTemplate,
  UniverDocsExtPlugin,
  writeDocTemplateMetadataToSnapshot,
} from '../index';

interface IGoldenProtocolCase {
  id: string;
  protocolRevision?: string;
  description: string;
  inputSnapshot: IDocumentData;
  data: Record<string, unknown>;
  expectedSnapshot?: IDocumentData;
  expectedError?: {
    code: string;
  };
  expectedAssertions?: {
    tableId: string;
    tableRowCount: number;
    repeatHeaderRow: boolean;
    firstRowRepeatHeaderFlag: number;
    docxHasTblHeader: boolean;
    cellTexts: string[][];
  };
}

interface IGoldenProtocolFixtureFile {
  protocol: string;
  version: string;
  protocolRevision?: string;
  npmVersionMapping?: Record<string, string>;
  cases: IGoldenProtocolCase[];
}

function extractZipEntryText(zipBytes: Uint8Array, entryName: string): string | null {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder();
  let pos = 0;
  while (pos + 30 <= zipBytes.length) {
    const sig = view.getUint32(pos, true);
    if (sig !== 0x04034b50) break;
    const method = view.getUint16(pos + 8, true);
    const compSize = view.getUint32(pos + 18, true);
    const nameLen = view.getUint16(pos + 26, true);
    const extraLen = view.getUint16(pos + 28, true);
    const name = decoder.decode(zipBytes.subarray(pos + 30, pos + 30 + nameLen));
    const dataStart = pos + 30 + nameLen + extraLen;
    if (name === entryName) {
      const slice = zipBytes.subarray(dataStart, dataStart + compSize);
      const raw = method === 8 ? new Uint8Array(nodeInflateRawSync(slice)) : slice;
      return decoder.decode(raw);
    }
    pos = dataStart + compSize;
  }
  return null;
}

function assertStrictStoryInvariants(body: IDocumentBody | undefined): void {
  expect(body).toBeDefined();
  if (!body) return;

  const crIndices: number[] = [];
  const lfIndices: number[] = [];
  for (let i = 0; i < body.dataStream.length; i++) {
    if (body.dataStream[i] === DataStreamTreeTokenType.PARAGRAPH) crIndices.push(i);
    if (body.dataStream[i] === DataStreamTreeTokenType.SECTION_BREAK) lfIndices.push(i);
  }

  expect((body.paragraphs ?? []).map((p) => p.startIndex)).toEqual(crIndices);
  expect((body.sectionBreaks ?? []).map((s) => s.startIndex)).toEqual(lfIndices);

  for (const tr of body.textRuns ?? []) {
    expect(tr.ed).toBeGreaterThan(tr.st);
    expect(tr.ed).toBeLessThanOrEqual(body.dataStream.length);
    const bgLower = tr.ts?.bg?.rgb?.toLowerCase();
    expect(bgLower).not.toBe('#f3f5ff');
    expect(bgLower).not.toBe('#eeeff1');
    const clLower = tr.ts?.cl?.rgb?.toLowerCase();
    expect(clLower).not.toBe('#7d8698');
    expect(clLower).not.toBe('#9ca3af');
  }
}

describe('Word Template Protocol v1 Golden Fixtures & Cross-Language Contract', () => {
  const fixturePath = resolve(__dirname, '../../fixtures/word-template-protocol-v1.json');
  const fixture = JSON.parse(readFileSync(fixturePath, 'utf8')) as IGoldenProtocolFixtureFile;

  it('loads all 15 canonical golden fixture cases and protocolRevision/npmVersionMapping metadata from word-template-protocol-v1.json', () => {
    expect(fixture.version).toBe('1.0');
    expect(fixture.protocolRevision).toBe('1.1');
    expect(fixture.npmVersionMapping).toEqual({
      '1.0': '>=1.6.211',
      '1.1': '>=1.6.216',
    });
    expect(fixture.cases.map((c) => c.id)).toEqual([
      'explicit-listkey-multi-rows-repeat-header',
      'explicit-listkey-single-row',
      'explicit-listkey-zero-rows-keep-blank',
      'explicit-listkey-zero-rows-placeholder',
      'explicit-listkey-zero-rows-remove',
      'repeat-header-disabled',
      'single-row-table-zero-rows-remove-fallback',
      'dotted-listkey-nested-items',
      'implicit-autodetected-row-loop',
      'multi-loop-rows-single-table',
      'error-detail-row-vertical-merge',
      'error-detail-row-nested-table',
      'header-footer-dynamic-page-numpages-fields',
      'fifty-five-rows-multipage-repeat-header',
      'root-scalar-and-missing-bound-field',
    ]);

    // D7: Verify WORD_TEMPLATE_PROTOCOL.md specifies CustomRangeType.SDT = 2 everywhere and documents version mapping
    const specDocPath = resolve(__dirname, '../../WORD_TEMPLATE_PROTOCOL.md');
    const specMarkdown = readFileSync(specDocPath, 'utf8');
    expect(specMarkdown).toContain('rangeType = 2');
    expect(specMarkdown).toContain('"rangeType": 2');
    expect(specMarkdown).not.toContain('rangeType = 7');
    expect(specMarkdown).not.toContain('"rangeType": 7');
    expect(specMarkdown).toContain('UNSUPPORTED_ROW_LOOP_STRUCTURE');
    expect(specMarkdown).toContain('>=1.6.216');
  });

  for (const goldenCase of fixture.cases) {
    it(`verifies golden case "${goldenCase.id}": exact snapshot or protocol error parity, idempotency, and zero-refill encodeDocx`, async () => {
      if (goldenCase.expectedError) {
        let thrown: unknown;
        try {
          fillDatasetIntoDocSnapshot(goldenCase.inputSnapshot, goldenCase.data);
        } catch (err) {
          thrown = err;
        }
        expect(thrown).toBeInstanceOf(DocTemplateProtocolError);
        expect((thrown as DocTemplateProtocolError).code).toBe(goldenCase.expectedError.code);
        return;
      }

      expect(goldenCase.expectedSnapshot).toBeDefined();
      const expectedSnap = goldenCase.expectedSnapshot!;

      // 1. Exact deep equality against golden expectedSnapshot
      const filled = fillDatasetIntoDocSnapshot(goldenCase.inputSnapshot, goldenCase.data);
      expect(filled).toEqual(expectedSnap);
      expect(filled.body?.dataStream).not.toMatch(/(?:\$|#)\{/);

      // 2. Strict 1:1 \r <-> paragraphs[] & \n <-> sectionBreaks[] & clean chrome invariants
      assertStrictStoryInvariants(filled.body);
      for (const hdr of Object.values(filled.headers ?? {})) {
        assertStrictStoryInvariants(hdr?.body);
      }
      for (const ftr of Object.values(filled.footers ?? {})) {
        assertStrictStoryInvariants(ftr?.body);
      }

      if (goldenCase.id === 'header-footer-dynamic-page-numpages-fields') {
        const hdrInstrs = (filled.headers?.defaultHeader?.body?.customRanges ?? [])
          .map((r) => extractDocFieldInstruction(r))
          .filter(Boolean);
        const ftrInstrs = (filled.footers?.defaultFooter?.body?.customRanges ?? [])
          .map((r) => extractDocFieldInstruction(r))
          .filter(Boolean);
        expect(hdrInstrs).toEqual(['PAGE']);
        expect(ftrInstrs).toEqual(['PAGE', 'NUMPAGES']);
      }

      // 3. Consumed tableRowLoops stripped from YUDAO_DOCS_TEMPLATE_RESOURCE for idempotency
      const filledMeta = readDocTemplateMetadataFromSnapshot(filled);
      expect(filledMeta.tableRowLoops).toBeUndefined();

      // 4. Idempotency: re-running fillDatasetIntoDocSnapshot on expectedSnapshot does NOT double-expand rows
      const refilled = fillDatasetIntoDocSnapshot(expectedSnap, goldenCase.data);
      expect(refilled).toEqual(expectedSnap);

      // 5. Direct encodeDocx(expectedSnapshot) with NO second `data` arg produces valid .docx matching assertions
      const docxBytes = exportDocxBytes(expectedSnap);
      expect(docxBytes.byteLength).toBeGreaterThan(200);

      if (goldenCase.expectedAssertions) {
        const docXml = extractZipEntryText(docxBytes, 'word/document.xml') ?? '';
        expect(docXml).toContain('<w:tbl>');
        expect(docXml.includes('<w:tblHeader/>')).toBe(
          goldenCase.expectedAssertions.docxHasTblHeader
        );
        expect(docXml).not.toContain('w:fill="F3F5FF"');
        expect(docXml).not.toContain('w:fill="EEEFF1"');

        const { documentData: decodedDoc } = await parseDocxBytesWithReport(
          docxBytes,
          expectedSnap.title
        );
        const decodedTables = listDocTables(decodedDoc);
        expect(decodedTables.length).toBe(1);
        expect(decodedTables[0].rowCount).toBe(goldenCase.expectedAssertions.tableRowCount);
        expect(decodedTables[0].repeatHeaderRow).toBe(goldenCase.expectedAssertions.repeatHeaderRow);
        expect(decodedTables[0].rows.map((r) => r.cellTexts)).toEqual(
          goldenCase.expectedAssertions.cellTexts
        );
        const decodedTblSource = decodedDoc.tableSource?.[decodedTables[0].tableId];
        expect(decodedTblSource?.tableRows?.[0]?.repeatHeaderRow).toBe(
          goldenCase.expectedAssertions.firstRowRepeatHeaderFlag
        );
      }
    });
  }

  it('supports nested listKey ("order.items"), auto-detected SDT bindingPath loops, multi-line \\r cells, safe multi-row remove fallback, and .docx tableRowLoops round-trip', async () => {
    const tpl = buildStructuredDocData({
      id: 'tpl-nested-and-roundtrip',
      title: '嵌套明细与往返测试',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_nested',
          repeatHeaderRow: true,
          headerRowCount: 1,
          rows: [
            ['序号', '物料与描述', '仓库', '含税价'],
            [
              '${order.items._index}',
              '${name}\n${spec}',
              '${order.warehouse}',
              {
                text: '',
                paragraphs: [
                  {
                    segments: [
                      {
                        sdt: {
                          id: 'sdt_nested_price',
                          kind: 'text',
                          alias: '含税价',
                          tag: 'price',
                          bindingPath: 'order.items.price',
                          prefix: '¥',
                          anchorTextStyle: { ff: 'SimSun', fs: 10.5 },
                        },
                      },
                    ],
                  },
                ],
              },
            ],
          ],
          rowLoop: {
            rowIndex: 1,
            listKey: 'order.items',
            repeatHeaderRow: true,
            emptyStrategy: 'keep-blank',
          },
        },
        {
          kind: 'table',
          tableId: 'tbl_auto_sdt',
          repeatHeaderRow: false,
          rows: [
            ['自动识别列A', '自动识别列B'],
            [
              {
                text: '',
                paragraphs: [
                  {
                    segments: [
                      {
                        sdt: {
                          id: 'sdt_auto_col_a',
                          kind: 'text',
                          alias: '子项名',
                          tag: 'sub_name',
                          bindingPath: 'subItems.title',
                        },
                      },
                    ],
                  },
                ],
              },
              {
                text: '',
                paragraphs: [
                  {
                    segments: [
                      {
                        sdt: {
                          id: 'sdt_auto_col_b',
                          kind: 'text',
                          alias: '序号',
                          tag: 'subItems._index',
                        },
                      },
                    ],
                  },
                ],
              },
            ],
          ],
        },
      ],
    });

    // 1. Round-trip unfilled template through .docx and verify `tableRowLoops` + `tableRepeatHeaders` remap to new table IDs
    const tplDocxBytes = exportDocxBytes(tpl);
    const { documentData: reimportedTpl } = await parseDocxBytesWithReport(tplDocxBytes, '往返模板');
    const reimportedMeta = readDocTemplateMetadataFromSnapshot(reimportedTpl);
    const reimportedFirstTblId = reimportedTpl.body!.tables![0]!.tableId;
    expect(reimportedMeta.tableRowLoops?.[`${reimportedFirstTblId}:1`]).toMatchObject({
      tableId: reimportedFirstTblId,
      rowIndex: 1,
      listKey: 'order.items',
      repeatHeaderRow: true,
      emptyStrategy: 'keep-blank',
    });
    expect(reimportedMeta.tableRepeatHeaders?.[reimportedFirstTblId]).toBe(1);

    // 2. Fill dataset on reimported template: nested `order.items`, multi-line `\r` cell, root fallback `${order.warehouse}`, and auto-detected SDT loop `subItems`
    const filled = fillDatasetIntoDocSnapshot(reimportedTpl, {
      order: {
        warehouse: '华南中心仓',
        items: [
          { name: '边缘网关', spec: '双网口\n工业级', price: '3600' },
          { name: '传感器阵列', spec: 'IP67', price: '950' },
        ],
      },
      subItems: [{ title: '交付批次一' }, { title: '交付批次二' }],
    });

    assertStrictStoryInvariants(filled.body);
    const filledTables = listDocTables(filled);
    expect(filledTables[0].rowCount).toBe(3);
    expect(filledTables[0].rows[1].cellTexts).toEqual([
      '1',
      '边缘网关\n双网口\n工业级',
      '华南中心仓',
      '¥3600',
    ]);
    expect(filledTables[0].rows[2].cellTexts).toEqual(['2', '传感器阵列\nIP67', '华南中心仓', '¥950']);
    expect(filledTables[1].rowCount).toBe(3);
    expect(filledTables[1].rows[1].cellTexts).toEqual(['交付批次一', '1']);
    expect(filledTables[1].rows[2].cellTexts).toEqual(['交付批次二', '2']);

    // 3. Safe `emptyStrategy: 'remove'` when ALL rows of a 2-row table are empty `'remove'` loop rows -> keeps 1 blank row
    const allRemoveTpl = buildStructuredDocData({
      id: 'tpl-all-remove',
      title: '全空行移除安全兜底',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_two_loops',
          repeatHeaderRow: false,
          rows: [
            ['${a.name}'],
            ['${b.name}'],
          ],
        },
      ],
    });
    writeDocTemplateMetadataToSnapshot(allRemoveTpl, {
      tableRowLoops: {
        'tbl_two_loops:0': { tableId: 'tbl_two_loops', rowIndex: 0, listKey: 'a', emptyStrategy: 'remove' },
        'tbl_two_loops:1': { tableId: 'tbl_two_loops', rowIndex: 1, listKey: 'b', emptyStrategy: 'remove' },
      },
    });
    const safeRemoved = fillDatasetIntoDocSnapshot(allRemoveTpl, { a: null, b: undefined });
    assertStrictStoryInvariants(safeRemoved.body);
    const safeTbl = listDocTables(safeRemoved)[0]!;
    expect(safeTbl.rowCount).toBe(1);
    expect(safeTbl.rows[0].cellTexts).toEqual(['']);

    // 4. Explicit `visualChrome: 'highlight'` preserves highlight when requested, whereas `stripDocEditorChromeForView` strips unset editor chrome
    const highlightDoc = buildStructuredDocData({
      id: 'tpl-highlight-vs-clean',
      title: '外观对比',
      paragraphs: [
        {
          segments: [
            {
              sdt: {
                id: 's_explicit_hl',
                kind: 'text',
                alias: '显式高亮',
                tag: 'hlField',
                visualChrome: 'highlight',
              },
              value: '保留底色',
            },
            ' ',
            {
              sdt: {
                id: 's_default_chrome',
                kind: 'text',
                alias: '默认无底色',
                tag: 'defField',
              },
              value: '去除编辑器底色',
            },
          ],
        },
      ],
    });
    const stripped = stripDocEditorChromeForView(highlightDoc);
    expect(stripped.body?.textRuns?.[0]?.ts?.bg?.rgb?.toLowerCase()).toBe('#f3f5ff');
    expect(stripped.body?.textRuns?.[1]?.ts?.bg).toBeUndefined();
    expect(BooleanNumber.TRUE).toBe(1);
  });
});

describe('DocIoService Capabilities, defaultIoTarget, & Staged Import Contract', () => {
  it('computes per-format capabilities (browserFormats & serverFormats), honors defaultIoTarget, normalizes string warnings, and never mutates live document on importDocWithReport', async () => {
    const io = new DocIoService();

    // 1. Default pure-browser capabilities
    const initialCaps = io.getIoCapabilities();
    expect(initialCaps.defaultIoTarget).toBe('auto');
    expect(initialCaps.recommendedDefaultTarget).toBe('browser');
    expect(Object.keys(initialCaps.formats.import).sort()).toEqual(
      [...DOC_IO_CAPABILITY_FORMATS].sort()
    );
    expect(Object.keys(initialCaps.formats.export).sort()).toEqual(
      [...DOC_IO_CAPABILITY_FORMATS].sort()
    );
    expect(initialCaps.formats.import.docx).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(initialCaps.formats.import.pdf).toEqual({
      browser: false,
      server: false,
      defaultTarget: 'browser',
    });
    expect(initialCaps.formats.export.pdf).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });

    // 2. Server adapter with serverFormats & envelope `{ snapshot, warnings: [string, obj] }`
    const serverReturnedSnap = buildStructuredDocData({
      id: 'server-staged-doc',
      title: '服务端解析草稿',
      paragraphs: [{ segments: ['服务端解析内容'] }],
    });
    io.setAdapter({
      name: 'enterprise-poi-gateway',
      browserFormats: { import: ['docx', 'md', 'json'], export: ['docx', 'pdf', 'html'] },
      serverFormats: { import: ['docx', 'doc'], export: ['docx', 'pdf'] },
      importDoc: async () => ({
        snapshot: serverReturnedSnap,
        warnings: [
          '字体 SimFang 回退至默认字体',
          { code: 'WMF_SKIPPED', message: '已忽略旧版 WMF 图元' },
        ],
      }),
    });

    const autoServerCaps = io.getIoCapabilities();
    expect(autoServerCaps.recommendedDefaultTarget).toBe('server');
    expect(autoServerCaps.formats.import.docx).toEqual({
      browser: true,
      server: true,
      defaultTarget: 'server',
    });
    expect(autoServerCaps.formats.import.md).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(autoServerCaps.formats.export.html).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });

    // 3. `defaultIoTarget` override via `UniverDocsExtPlugin` config & non-mutating `importDocWithReport`
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin, {
      defaultIoTarget: 'browser',
      io: io.getAdapter(),
    });
    const api = FUniver.newAPI(univer);
    const liveDoc = api.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'live-editor-unit',
        title: '原始在线文档',
        paragraphs: [{ segments: ['原始未改动正文'] }],
      })
    );
    const extIo = univer.__getInjector().get(IDocIoService);
    expect(extIo.getDefaultIoTarget()).toBe('browser');
    expect(extIo.getIoCapabilities().recommendedDefaultTarget).toBe('browser');
    expect(extIo.getIoCapabilities().formats.import.docx.defaultTarget).toBe('browser');

    // Stage a .docx via default target ('browser' because defaultIoTarget === 'browser')
    const sampleDocxBytes = exportDocxBytes(
      buildStructuredDocData({ title: '本地上传合同', paragraphs: [{ segments: ['本地上传正文'] }] })
    );
    const docxFile = new File([sampleDocxBytes.buffer as ArrayBuffer], 'uploaded-contract.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const browserOutcome = await extIo.importDocWithReport(docxFile, { unitId: liveDoc.getId() });
    expect(browserOutcome.executedBy).toBe('browser');
    expect(browserOutcome.fileName).toBe('uploaded-contract.docx');
    expect(browserOutcome.snapshot).toBe(browserOutcome.documentData);
    expect(browserOutcome.snapshot.body?.dataStream).toContain('本地上传正文');
    // Live document MUST remain untouched until host/UI explicitly confirms!
    expect(liveDoc.save().body?.dataStream).toContain('原始未改动正文');

    // Switch defaultIoTarget to 'server' and verify string warning normalization + live doc still untouched
    extIo.setDefaultIoTarget('server');
    expect(extIo.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    const serverOutcome = await extIo.importDocWithReport(docxFile, { unitId: liveDoc.getId() });
    expect(serverOutcome.executedBy).toBe('server');
    expect(serverOutcome.fileName).toBe('uploaded-contract.docx');
    expect(serverOutcome.snapshot.body?.dataStream).toContain('服务端解析内容');
    expect(serverOutcome.warnings).toEqual([
      { code: 'SERVER_IMPORT_WARNING', message: '字体 SimFang 回退至默认字体' },
      { code: 'WMF_SKIPPED', message: '已忽略旧版 WMF 图元' },
    ]);
    expect(liveDoc.save().body?.dataStream).toContain('原始未改动正文');

    univer.dispose();
    io.dispose();
  });

  it('U3: supports AbortSignal across importDocWithReport, importDoc, exportDoc, and exportDocFromUnit without staging or mutating after abort', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const api = FUniver.newAPI(univer);
    const liveDoc = api.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'abort-unit-1',
        title: '中断测试主文档',
        paragraphs: [{ segments: ['初始安全文本'] }],
      })
    );
    const ioService = univer.__getInjector().get(IDocIoService);

    let capturedImportSignal: AbortSignal | undefined;
    let capturedExportSignal: AbortSignal | undefined;
    const serverImportSpy = vi.fn(
      async (_file: File, ctx: { signal?: AbortSignal }) => {
        capturedImportSignal = ctx.signal;
        await new Promise((r) => setTimeout(r, 60));
        return buildStructuredDocData({
          title: '不应被应用的快照',
          paragraphs: [{ segments: ['超时后返回脏数据'] }],
        });
      }
    );
    const serverExportSpy = vi.fn(async (ctx: { signal?: AbortSignal }) => {
      capturedExportSignal = ctx.signal;
      await new Promise((r) => setTimeout(r, 60));
      return new Uint8Array([1, 2, 3, 4]);
    });

    ioService.setAdapter({
      name: 'abort-aware-server',
      defaultIoTarget: 'server',
      importDoc: serverImportSpy,
      exportDoc: serverExportSpy,
    });

    const dummyFile = new File(['# hello'], 'draft.md', { type: 'text/markdown' });

    // 1. Pre-aborted signal rejects with AbortError before invoking adapter
    const preAborted = new AbortController();
    preAborted.abort();
    await expect(
      ioService.importDocWithReport(dummyFile, {
        unitId: liveDoc.getId(),
        target: 'server',
        signal: preAborted.signal,
      })
    ).rejects.toMatchObject({ name: 'AbortError' });
    expect(serverImportSpy).not.toHaveBeenCalled();

    await expect(
      ioService.exportDocFromUnit(liveDoc.getId(), {
        format: 'docx',
        target: 'server',
        signal: preAborted.signal,
      })
    ).rejects.toMatchObject({ name: 'AbortError' });
    expect(serverExportSpy).not.toHaveBeenCalled();

    // 2. Mid-flight abort during importFileWithReport rejects with AbortError, passes signal to adapter, and never mutates liveDoc
    const midImportCtrl = new AbortController();
    const importPromise = liveDoc.importDocFileWithReport(dummyFile, {
      target: 'server',
      signal: midImportCtrl.signal,
    });
    setTimeout(() => midImportCtrl.abort(), 10);
    await expect(importPromise).rejects.toMatchObject({ name: 'AbortError' });
    expect(capturedImportSignal).toBe(midImportCtrl.signal);
    expect(capturedImportSignal?.aborted).toBe(true);
    // Wait past the server handler's 60ms timer to prove late completion never mutates liveDoc
    await new Promise((r) => setTimeout(r, 80));
    expect(liveDoc.save().body?.dataStream).toContain('初始安全文本');
    expect(liveDoc.save().body?.dataStream).not.toContain('超时后返回脏数据');

    // 3. Mid-flight abort during exportDocFromUnit rejects with AbortError and passes signal to adapter
    const midExportCtrl = new AbortController();
    const exportPromise = ioService.exportDocFromUnit(liveDoc.getId(), {
      format: 'pdf',
      target: 'server',
      signal: midExportCtrl.signal,
    });
    setTimeout(() => midExportCtrl.abort(), 10);
    await expect(exportPromise).rejects.toMatchObject({ name: 'AbortError' });
    expect(capturedExportSignal).toBe(midExportCtrl.signal);
    expect(capturedExportSignal?.aborted).toBe(true);

    // 4. Non-aborted exportDocFromUnit succeeds cleanly on browser target
    const validPdf = await ioService.exportDocFromUnit(liveDoc.getId(), {
      format: 'pdf',
      target: 'browser',
    });
    expect(validPdf.byteLength).toBeGreaterThan(200);

    univer.dispose();
  });
});

describe('D1 Atomicity, U8 Template Summary Utilities, & §6 PDF Header/Footer PAGE/NUMPAGES Evaluation', () => {
  it('D1: validates snapshot upfront and atomically rolls back headers, footers, drawings, styles, tableSource, and DocSdtService metadata when body mutation returns false or throws', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const api = FUniver.newAPI(univer);
    const commandService = univer.__getInjector().get(ICommandService);
    const sdtService = univer.__getInjector().get(IDocSdtService);

    const initialHeader = buildStructuredDocData({
      title: 'hdr',
      paragraphs: [{ segments: ['原始页眉'] }],
    });
    const initialFooter = buildStructuredDocData({
      title: 'ftr',
      paragraphs: [{ segments: ['原始页脚'] }],
    });
    const baseSnap = buildStructuredDocData({
      id: 'atomic-doc-unit',
      title: '原子性测试文档',
      paragraphs: [
        {
          segments: [
            '正文前缀：',
            {
              sdt: {
                id: 'sdt_locked_orig',
                kind: 'text',
                alias: '锁定字段',
                tag: 'locked_field',
                lock: 'sdtContentLocked',
              },
              value: '原始锁定值',
            },
          ],
        },
      ],
    });
    baseSnap.headers = { defaultHeader: { headerId: 'defaultHeader', body: initialHeader.body! } };
    baseSnap.footers = { defaultFooter: { footerId: 'defaultFooter', body: initialFooter.body! } };

    const doc = api.createEnterpriseDoc(baseSnap, {
      sampleData: { keepMe: 'original' },
    });
    const unitId = doc.getId();
    const baselineSnapshot = Tools.deepClone(doc.save());
    const baselineMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));

    // 1. Invalid snapshots rejected upfront with zero side effects
    for (const invalidSnap of [
      null as any,
      {} as any,
      { body: { dataStream: 123 } } as any,
      { body: { dataStream: '缺少结尾换行' } } as any,
    ]) {
      expect(
        commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
          unitId,
          snapshot: invalidSnap,
        })
      ).toBe(false);
      expect(doc.save()).toEqual(baselineSnapshot);
      expect(sdtService.getTemplateMetadata(unitId)).toEqual(baselineMeta);
    }

    // 2. Replacement snapshot carrying brand-new headers, footers, tableSource, styles, drawings, and metadata
    const incomingHdr = buildStructuredDocData({
      title: 'new-hdr',
      paragraphs: [{ segments: ['新页眉脏数据'] }],
    });
    const incomingFtr = buildStructuredDocData({
      title: 'new-ftr',
      paragraphs: [{ segments: ['新页脚脏数据'] }],
    });
    const candidateSnap = buildStructuredDocData({
      id: unitId,
      title: '候选替换快照',
      blocks: [
        { kind: 'paragraph', segments: ['全新替换正文'] },
        { kind: 'table', tableId: 'tbl_new', rows: [['A', 'B']] },
      ],
    });
    candidateSnap.headers = { defaultHeader: { headerId: 'defaultHeader', body: incomingHdr.body! } };
    candidateSnap.footers = { defaultFooter: { footerId: 'defaultFooter', body: incomingFtr.body! } };
    candidateSnap.styles = { CustomStyle1: { n: 'CustomStyle1' } as any };
    writeDocTemplateMetadataToSnapshot(candidateSnap, {
      sampleData: { mutated: true },
      tableRowLoops: {
        'tbl_new:0': { tableId: 'tbl_new', rowIndex: 0, listKey: 'items' },
      },
    });

    // 2a. View mode without allowInViewMode returns false and keeps auxiliary state untouched
    doc.setMode('view');
    const viewSnapBaseline = Tools.deepClone(doc.save());
    expect(
      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: candidateSnap,
      })
    ).toBe(false);
    expect(doc.save()).toEqual(viewSnapBaseline);
    expect(sdtService.getTemplateMetadata(unitId)).toEqual(baselineMeta);
    doc.setMode('design');
    const designSnapBaseline = Tools.deepClone(doc.save());

    // 2b. Simulate RichTextEditingMutation returning false on the main body replace (after unlock op!)
    const origSyncExec = commandService.syncExecuteCommand.bind(commandService);
    let richMutationCallCount = 0;
    const falseSpy = vi
      .spyOn(commandService, 'syncExecuteCommand')
      .mockImplementation((id: string, params?: any, options?: any) => {
        if (id === RichTextEditingMutation.id) {
          richMutationCallCount += 1;
          // Let intermediate unlock op succeed if triggered, then fail main body replace!
          if (!params?.noHistory) {
            return false as any;
          }
        }
        return origSyncExec(id, params, options);
      });

    expect(
      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: candidateSnap,
      })
    ).toBe(false);
    expect(richMutationCallCount).toBeGreaterThan(0);
    falseSpy.mockRestore();

    expect(doc.save()).toEqual(designSnapBaseline);
    expect(sdtService.getTemplateMetadata(unitId)).toEqual(baselineMeta);

    // 2c. Simulate RichTextEditingMutation throwing an exception mid-flight
    const throwSpy = vi
      .spyOn(commandService, 'syncExecuteCommand')
      .mockImplementation((id: string, params?: any, options?: any) => {
        if (id === RichTextEditingMutation.id && !params?.noHistory) {
          throw new Error('Simulated body mutation failure');
        }
        return origSyncExec(id, params, options);
      });

    expect(
      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: candidateSnap,
      })
    ).toBe(false);
    throwSpy.mockRestore();

    expect(doc.save()).toEqual(designSnapBaseline);
    expect(sdtService.getTemplateMetadata(unitId)).toEqual(baselineMeta);

    // 3. Normal execution without failure succeeds cleanly
    expect(
      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: candidateSnap,
      })
    ).toBe(true);
    expect(doc.save().body?.dataStream).toContain('全新替换正文');
    expect(doc.save().headers?.defaultHeader?.body?.dataStream).toContain('新页眉脏数据');

    univer.dispose();
  });

  it('U8: exports stateless extractDocInlinePlaceholders, parseDocBindingKey, INLINE_VALUE_TOKEN_RE, and summarizeDocTemplate across body, headers, and footers', () => {
    expect(INLINE_VALUE_TOKEN_RE).toBeInstanceOf(RegExp);

    // Stateless regex behavior across repeated calls and syntax modes
    const sampleText = '标题：${reportTitle}，客户：${order.customerName}，合计：#{summary.total}';
    const both1 = extractDocInlinePlaceholders(sampleText);
    const both2 = extractDocInlinePlaceholders(sampleText, 'both');
    expect(both1).toEqual(both2);
    expect(both1.map((m) => ({ token: m.token, rawKey: m.rawKey, datasetCode: m.datasetCode, fieldPath: m.fieldPath, syntax: m.syntax }))).toEqual([
      { token: '${reportTitle}', rawKey: 'reportTitle', datasetCode: undefined, fieldPath: 'reportTitle', syntax: 'dollar' },
      { token: '${order.customerName}', rawKey: 'order.customerName', datasetCode: 'order', fieldPath: 'customerName', syntax: 'dollar' },
      { token: '#{summary.total}', rawKey: 'summary.total', datasetCode: 'summary', fieldPath: 'total', syntax: 'hash' },
    ]);
    expect(extractDocInlinePlaceholders(sampleText, 'dollar').map((m) => m.rawKey)).toEqual([
      'reportTitle',
      'order.customerName',
    ]);
    expect(extractDocInlinePlaceholders(sampleText, 'hash').map((m) => m.rawKey)).toEqual([
      'summary.total',
    ]);

    expect(parseDocBindingKey('order.customerName')).toEqual({
      rawKey: 'order.customerName',
      datasetCode: 'order',
      fieldPath: 'customerName',
    });
    expect(parseDocBindingKey('title')).toEqual({
      rawKey: 'title',
      fieldPath: 'title',
    });
    expect(parseDocBindingKey('#items.price')).toEqual({
      rawKey: '#items.price',
      datasetCode: 'items',
      fieldPath: 'price',
    });

    // Build template with body + header + footer SDTs, inline placeholders, tableRowLoops, and PAGE/NUMPAGES fields
    const hdrSnap = buildStructuredDocData({
      title: 'hdr',
      paragraphs: [
        {
          segments: [
            '单号：${order.orderNo} ',
            {
              sdt: {
                id: 'sdt_hdr_dept',
                kind: 'text',
                alias: '部门',
                tag: 'deptName',
                bindingPath: 'org.deptName',
              },
            },
          ],
        },
      ],
    });
    const ftrSnap = buildStructuredDocData({
      title: 'ftr',
      paragraphs: [
        {
          segments: [
            '编制人：#{authorName} | 第 ',
            {
              docField: {
                id: 'fld_p',
                fieldType: 'PAGE',
                instrText: 'PAGE',
                value: '1',
              },
            },
            ' / ',
            {
              docField: {
                id: 'fld_np',
                fieldType: 'NUMPAGES',
                instrText: 'NUMPAGES',
                value: '1',
              },
            },
          ],
        },
      ],
    });
    const tplSnap = buildStructuredDocData({
      id: 'tpl-summary-check',
      title: '模板汇总检查',
      blocks: [
        {
          kind: 'paragraph',
          segments: [
            '标题：${reportTitle} ',
            {
              sdt: {
                id: 'sdt_body_cust',
                kind: 'text',
                alias: '客户名称',
                tag: 'customerName',
                bindingPath: 'order.customerName',
              },
            },
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl_summary_items',
          rows: [
            ['品名', '单价'],
            ['${items.name}', '${items.price}'],
          ],
          rowLoop: {
            rowIndex: 1,
            listKey: 'items',
            repeatHeaderRow: true,
          },
        },
      ],
    });
    tplSnap.headers = { defaultHeader: { headerId: 'defaultHeader', body: hdrSnap.body! } };
    tplSnap.footers = { defaultFooter: { footerId: 'defaultFooter', body: ftrSnap.body! } };

    // Verify parseSdtRangeToResolved directly on body SDT
    const bodySdtRange = tplSnap.body!.customRanges!.find(
      (r) => r.rangeType === CustomRangeType.SDT
    )!;
    const resolvedSdt = parseSdtRangeToResolved(tplSnap.body!, bodySdtRange);
    expect(resolvedSdt?.id).toBe('sdt_body_cust');
    expect(resolvedSdt?.bindingPath).toBe('order.customerName');

    const summary = summarizeDocTemplate(tplSnap);
    expect(summary.sdtCount).toBe(2);
    expect(summary.placeholderCount).toBe(5);
    expect(summary.hasDynamicPageFields).toBe(true);
    expect(summary.datasetCodes).toEqual(['order', 'items', 'org']);
    expect(summary.tableRowLoops).toHaveLength(1);
    expect(summary.tableRowLoops[0]).toMatchObject({
      tableId: 'tbl_summary_items',
      rowIndex: 1,
      listKey: 'items',
    });
    expect(summary.metadataKeys).toContain('tableRowLoops');
    expect(summary.bindings).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          source: 'sdt',
          scope: 'body',
          rawKey: 'order.customerName',
          datasetCode: 'order',
          fieldPath: 'customerName',
          controlId: 'sdt_body_cust',
          controlType: 'text',
        }),
        expect.objectContaining({
          source: 'placeholder',
          scope: 'body',
          rawKey: 'reportTitle',
          fieldPath: 'reportTitle',
        }),
        expect.objectContaining({
          source: 'sdt',
          scope: 'header',
          segmentId: 'defaultHeader',
          rawKey: 'org.deptName',
          datasetCode: 'org',
          fieldPath: 'deptName',
          controlId: 'sdt_hdr_dept',
          controlType: 'text',
        }),
        expect.objectContaining({
          source: 'placeholder',
          scope: 'footer',
          segmentId: 'defaultFooter',
          rawKey: 'authorName',
          fieldPath: 'authorName',
        }),
      ])
    );
  });

  it('§6: evaluates header/footer PAGE and NUMPAGES dynamic fields on every rendered PDF page (1..3) after .docx round-trip without duplicate synthetic footers', async () => {
    const hdrDoc = buildStructuredDocData({
      title: 'hdr',
      paragraphs: [
        {
          segments: [
            '企业年度报告 - 第 ',
            {
              docField: {
                id: 'hdr_pg',
                fieldType: 'PAGE',
                instrText: 'PAGE',
                value: '1',
                sourceKind: 'simple',
                preserveStyle: true,
              },
            },
            ' 页',
          ],
        },
      ],
    });
    const ftrDoc = buildStructuredDocData({
      title: 'ftr',
      paragraphs: [
        {
          paragraphStyle: { horizontalAlign: 2 as any },
          segments: [
            '第 ',
            {
              docField: {
                id: 'ftr_pg',
                fieldType: 'PAGE',
                instrText: 'PAGE',
                value: '1',
                sourceKind: 'simple',
                preserveStyle: true,
              },
            },
            ' 页 共 ',
            {
              docField: {
                id: 'ftr_total',
                fieldType: 'NUMPAGES',
                instrText: 'NUMPAGES',
                value: '1',
                sourceKind: 'complex',
                preserveStyle: true,
              },
            },
            ' 页 (',
            {
              docField: {
                id: 'ftr_pg_slash',
                fieldType: 'PAGE',
                instrText: 'PAGE',
                value: '1',
                sourceKind: 'simple',
                preserveStyle: true,
              },
            },
            ' / ',
            {
              docField: {
                id: 'ftr_total_slash',
                fieldType: 'NUMPAGES',
                instrText: 'NUMPAGES',
                value: '1',
                sourceKind: 'complex',
                preserveStyle: true,
              },
            },
            ')',
          ],
        },
      ],
    });

    const threePageDoc = buildStructuredDocData({
      id: 'doc-3page-dynamic-hf',
      title: '三页动态页码测试',
      paragraphs: [
        { segments: ['第一页正文内容段落'] },
        { segments: [{ pageBreak: true }, '第二页正文内容段落'] },
        { segments: [{ pageBreak: true }, '第三页正文内容段落'] },
      ],
    });
    threePageDoc.headers = { defaultHeader: { headerId: 'defaultHeader', body: hdrDoc.body! } };
    threePageDoc.footers = { defaultFooter: { footerId: 'defaultFooter', body: ftrDoc.body! } };
    threePageDoc.documentStyle.defaultHeaderId = 'defaultHeader';
    threePageDoc.documentStyle.defaultFooterId = 'defaultFooter';

    // Encode to real OOXML .docx (emitting <w:fldSimple w:instr=" PAGE "> and <w:instrText> NUMPAGES </w:instrText>) and decode back!
    const docxBytes = exportDocxBytes(threePageDoc);
    const ftrXml = extractZipEntryText(docxBytes, 'word/footer1.xml') ?? '';
    expect(ftrXml).toContain('PAGE');
    expect(ftrXml).toContain('NUMPAGES');

    const { documentData: decodedDocx } = await parseDocxBytesWithReport(docxBytes, 'Decoded3Page');
    const pdfBytes = exportDocToPdfBytes(decodedDocx as IDocumentData);
    const pages = extractNativeTextSpansFromPdfBytes(pdfBytes);

    expect(pages).toHaveLength(3);
    expect(pages[0].text).toContain('第一页正文内容段落');
    expect(pages[0].text).toContain('企业年度报告 - 第 1 页');
    expect(pages[0].text).toContain('第 1 页 共 3 页 (1 / 3)');
    // Verify synthetic "Page 1 / 3" footer is suppressed when explicit document footer exists
    expect(pages[0].text).not.toContain('Page 1 / 3');

    expect(pages[1].text).toContain('第二页正文内容段落');
    expect(pages[1].text).toContain('企业年度报告 - 第 2 页');
    expect(pages[1].text).toContain('第 2 页 共 3 页 (2 / 3)');
    expect(pages[1].text).not.toContain('Page 2 / 3');

    expect(pages[2].text).toContain('第三页正文内容段落');
    expect(pages[2].text).toContain('企业年度报告 - 第 3 页');
    expect(pages[2].text).toContain('第 3 页 共 3 页 (3 / 3)');
    expect(pages[2].text).not.toContain('Page 3 / 3');

    // Verify startPageNo option shifts PAGE while keeping NUMPAGES equal to total physical pages (3)
    const shiftedPdfBytes = exportDocToPdfBytes(decodedDocx as IDocumentData, {
      startPageNo: 5,
    });
    const shiftedPages = extractNativeTextSpansFromPdfBytes(shiftedPdfBytes);
    expect(shiftedPages).toHaveLength(3);
    expect(shiftedPages[0].text).toContain('第 5 页 共 3 页 (5 / 3)');
    expect(shiftedPages[1].text).toContain('第 6 页 共 3 页 (6 / 3)');
    expect(shiftedPages[2].text).toContain('第 7 页 共 3 页 (7 / 3)');
  });
});
