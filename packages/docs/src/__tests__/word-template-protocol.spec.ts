import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import {
  BooleanNumber,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  DOC_IO_CAPABILITY_FORMATS,
  DocIoService,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  IDocIoService,
  listDocTables,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  stripDocEditorChromeForView,
  UniverDocsExtPlugin,
  writeDocTemplateMetadataToSnapshot,
} from '../index';

interface IGoldenProtocolCase {
  id: string;
  description: string;
  inputSnapshot: IDocumentData;
  data: Record<string, unknown>;
  expectedSnapshot: IDocumentData;
  expectedAssertions: {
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

  it('loads all 7 canonical golden fixture cases from word-template-protocol-v1.json', () => {
    expect(fixture.version).toBe('1.0');
    expect(fixture.cases.map((c) => c.id)).toEqual([
      'explicit-listkey-multi-rows-repeat-header',
      'explicit-listkey-single-row',
      'explicit-listkey-zero-rows-keep-blank',
      'explicit-listkey-zero-rows-placeholder',
      'explicit-listkey-zero-rows-remove',
      'repeat-header-disabled',
      'single-row-table-zero-rows-remove-fallback',
    ]);
  });

  for (const goldenCase of fixture.cases) {
    it(`verifies golden case "${goldenCase.id}": exact snapshot parity, idempotency, and zero-refill encodeDocx`, async () => {
      // 1. Exact deep equality against golden expectedSnapshot
      const filled = fillDatasetIntoDocSnapshot(goldenCase.inputSnapshot, goldenCase.data);
      expect(filled).toEqual(goldenCase.expectedSnapshot);

      // 2. Strict 1:1 \r <-> paragraphs[] & \n <-> sectionBreaks[] & clean chrome invariants
      assertStrictStoryInvariants(filled.body);
      for (const hdr of Object.values(filled.headers ?? {})) {
        assertStrictStoryInvariants(hdr?.body);
      }

      // 3. Consumed tableRowLoops stripped from YUDAO_DOCS_TEMPLATE_RESOURCE for idempotency
      const filledMeta = readDocTemplateMetadataFromSnapshot(filled);
      expect(filledMeta.tableRowLoops).toBeUndefined();

      // 4. Idempotency: re-running fillDatasetIntoDocSnapshot on expectedSnapshot does NOT double-expand rows
      const refilled = fillDatasetIntoDocSnapshot(goldenCase.expectedSnapshot, goldenCase.data);
      expect(refilled).toEqual(goldenCase.expectedSnapshot);

      // 5. Direct encodeDocx(expectedSnapshot) with NO second `data` arg produces valid .docx matching assertions
      const docxBytes = exportDocxBytes(goldenCase.expectedSnapshot);
      expect(docxBytes.byteLength).toBeGreaterThan(200);

      const docXml = extractZipEntryText(docxBytes, 'word/document.xml') ?? '';
      expect(docXml).toContain('<w:tbl>');
      expect(docXml.includes('<w:tblHeader/>')).toBe(goldenCase.expectedAssertions.docxHasTblHeader);
      expect(docXml).not.toContain('w:fill="F3F5FF"');
      expect(docXml).not.toContain('w:fill="EEEFF1"');

      const { documentData: decodedDoc } = await parseDocxBytesWithReport(
        docxBytes,
        goldenCase.expectedSnapshot.title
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
});
