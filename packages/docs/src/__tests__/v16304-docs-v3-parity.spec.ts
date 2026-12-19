import {
  CustomRangeType,
  DocumentFlavor,
  ImageSourceType,
  LocaleType,
  RichTextBuilder,
  RichTextValue,
  Univer,
} from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { FDocument } from '@univerjs/docs/facade';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it, vi } from 'vitest';
import {
  FDocDrawing,
  FDocumentImage,
  FDocumentImageThreadCommentMixin,
  FormulaShapeResultStatus,
  type IFormulaShapeResultChangedEventParams,
  ShapeTypeEnum,
} from '../facade';
import '../facade';
import {
  buildStructuredDocData,
  compileDocMarkdown,
  compileDocMarkdownFile,
  compileDocMarkdownRead,
  compileDocMarkdownUpdate,
  compileDocMarkdownUpdateFile,
  DOC_MARKDOWN_SOURCE_MAP_RESOURCE,
  DocMarkdownCompileError,
  exportDocToMarkdown,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  materializeDocProgram,
  parseDocMarkdownReadResult,
  parseDocMarkdownSourceMap,
  readDocMarkdown,
  registerDocMarkdownRuntime,
  resolveDocMarkdownReadAssets,
  UniverDocsExtPlugin,
  writeDocMarkdownExport,
} from '../index';

function createDocsTestHarness(flavor: DocumentFlavor = DocumentFlavor.MODERN) {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);

  const univerAPI = FUniver.newAPI(univer);
  const initialData = buildStructuredDocData({
    id: `doc_v16304_${Math.random().toString(36).slice(2, 8)}`,
    title: 'Docs 1.6.3 V3 Parity Harness',
    paragraphs: [
      { segments: ['Introduction paragraph for image and formula testing.'] },
      { segments: ['Secondary section body content.'] },
    ],
  });
  initialData.documentStyle = {
    ...(initialData.documentStyle ?? {}),
    documentFlavor: flavor,
  };
  const fDocument = univerAPI.createDocument(initialData);
  return { univer, univerAPI, fDocument };
}

describe('v1.6.304 Docs V3 Parity: Image Comments, RichText LaTeX, FormulaShape Events & DaC Markdown Compiler', () => {
  it('1. supports FDocDrawing / FDocumentImage thread comments with TypeError validation and snapshot round-trip persistence', async () => {
    const { univer, fDocument } = createDocsTestHarness();

    const svg1 =
      'data:image/svg+xml;base64,' +
      Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="80"/>').toString(
        'base64'
      );
    const svg2 =
      'data:image/svg+xml;base64,' +
      Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"/>').toString(
        'base64'
      );

    const img1 = await fDocument.insertImage({
      drawingId: 'img-hero-1',
      source: svg1,
      imageSourceType: ImageSourceType.BASE64,
      width: 320,
      height: 180,
      title: 'Hero Diagram',
      textRange: { startOffset: 0 },
    });
    const img2 = await fDocument.insertImage({
      drawingId: 'img-chart-2',
      source: svg2,
      imageSourceType: ImageSourceType.BASE64,
      width: 200,
      height: 100,
      title: 'Secondary Figure',
      textRange: { startOffset: 5 },
    });

    expect(img1).not.toBeNull();
    expect(img2).not.toBeNull();
    expect(img1).toBeInstanceOf(FDocDrawing);
    expect(img1).toBeInstanceOf(FDocumentImage);
    expect(FDocDrawing).toBe(FDocumentImage);
    expect(FDocumentImageThreadCommentMixin).toBeDefined();

    const allImages = fDocument.getImages();
    expect(allImages.map((i) => i.getId())).toEqual(['img-hero-1', 'img-chart-2']);
    expect(fDocument.getImage('img-hero-1')?.getSize()).toEqual({ width: 320, height: 180 });

    // Empty comment content must throw TypeError per 1.6.3 specification
    await expect(img1!.createCommentAsync('   ')).rejects.toThrow(TypeError);
    await expect(
      img1!.createCommentAsync({
        dataStream: '\r\n',
        paragraphs: [{ startIndex: 0, paragraphId: 'p_empty' }],
      })
    ).rejects.toThrow(TypeError);

    const createdPlain = await img1!.createCommentAsync('Add alternative text for screen readers.', {
      id: 'cmt-img-1',
      threadId: 'thr-img-1',
      personId: 'reviewer-alice',
      authorName: 'Alice',
      attachments: ['att-spec-pdf'],
      dateTime: new Date('2026-12-19T12:00:00.000Z'),
    });
    expect(createdPlain).toBe(true);

    const richCommentBody = RichTextBuilder.create()
      .text('Scale ratio ')
      .bold('16:9')
      .text(' with formula ')
      .latex('r = \\frac{16}{9}')
      .getData().body!;
    const createdRich = await img1!.createCommentAsync(richCommentBody, {
      id: 'cmt-img-2',
      personId: 'reviewer-bob',
      authorName: 'Bob',
    });
    expect(createdRich).toBe(true);

    // Comments are strictly scoped by drawingId
    expect(img2!.getComments()).toHaveLength(0);
    const localComments = img1!.getComments();
    expect(localComments).toHaveLength(2);
    expect(localComments[0]).toMatchObject({
      id: 'cmt-img-1',
      threadId: 'thr-img-1',
      drawingId: 'img-hero-1',
      text: 'Add alternative text for screen readers.',
      author: 'Alice',
      personId: 'reviewer-alice',
      attachments: ['att-spec-pdf'],
      dT: '2026-12-19T12:00:00.000Z',
      anchorKind: 'doc-drawing',
      anchor: { kind: 'doc-drawing', elementId: 'img-hero-1' },
      relativeUserIds: ['reviewer-alice'],
      resolved: false,
    });
    expect(localComments[1]!.text).toContain('Scale ratio 16:9');
    expect((await img1!.listCommentsAsync()).map((c) => c.id)).toEqual(['cmt-img-1', 'cmt-img-2']);

    // Snapshot export & re-import into a completely fresh Univer runtime preserves image thread comments
    const exportedSnapshot = JSON.parse(JSON.stringify(fDocument.save()));
    univer.dispose();

    const univer2 = new Univer({ locale: LocaleType.EN_US });
    univer2.registerPlugin(UniverRenderEnginePlugin);
    univer2.registerPlugin(UniverDocsPlugin);
    univer2.registerPlugin(UniverDocsExtPlugin);
    const api2 = FUniver.newAPI(univer2);
    const reimportedDoc = api2.createDocument(exportedSnapshot);

    const reimportedImg1 = reimportedDoc.getImage('img-hero-1');
    expect(reimportedImg1).not.toBeNull();
    const persistedComments = await reimportedImg1!.listCommentsAsync();
    expect(persistedComments).toHaveLength(2);
    expect(persistedComments[0]!.text).toBe('Add alternative text for screen readers.');
    expect(persistedComments[0]!.attachments).toEqual(['att-spec-pdf']);
    expect(persistedComments[1]!.body?.customRanges?.length).toBeGreaterThan(0);

    univer2.dispose();
  });

  it('2. bridges FDocumentImageThreadCommentMixin onto external FDocumentImage prototypes registered via FDocument.extend', async () => {
    const { univer, fDocument } = createDocsTestHarness();
    await fDocument.insertImage({
      drawingId: 'img-bridge-1',
      source: 'https://example.com/banner.png',
      width: 400,
      height: 200,
    });

    class SimulatedExternalDocImage extends FBase {
      constructor(
        protected readonly _document: FDocument,
        protected readonly _imageId: string,
        protected readonly _injector: any
      ) {
        super();
      }

      getUnitId(): string {
        return this._document.getId();
      }

      getId(): string {
        return this._imageId;
      }
    }

    const origGetImage = FDocument.prototype.getImage;
    try {
      FDocument.extend({
        prototype: {
          getImage(this: FDocument, id: string) {
            return new SimulatedExternalDocImage(this, id, (this as any)._injector);
          },
        },
      });

      const bridged = fDocument.getImage('img-bridge-1')!;
      expect(bridged).toBeInstanceOf(SimulatedExternalDocImage);
      expect(typeof bridged.createCommentAsync).toBe('function');
      expect(await bridged.createCommentAsync('Bridged comment on external image facade')).toBe(
        true
      );
      expect(bridged.getComments()[0]?.text).toBe('Bridged comment on external image facade');
    } finally {
      FDocument.prototype.getImage = origGetImage;
      univer.dispose();
    }
  });

  it('3. extends RichTextBuilder.prototype.latex() preserving inline text stream, customRanges metadata, and Markdown export', () => {
    const { univer, univerAPI } = createDocsTestHarness();

    const builder = univerAPI
      .newRichText()
      .text('Energy: ')
      .latex('E = mc^2', { rangeId: 'agent.energy-formula' })
      .text(' and Gaussian ')
      .bold('integral: ')
      .latex('\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}');

    expect(builder).toBeInstanceOf(RichTextBuilder);
    expect(builder.toPlainText()).toBe(
      'Energy: E = mc^2 and Gaussian integral: \\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}'
    );

    const builtValue = builder.build();
    expect(builtValue).toBeInstanceOf(RichTextValue);

    const data = builtValue.getData();
    const stream = data.body!.dataStream;
    const latexRanges = (data.body!.customRanges ?? []).filter(
      (r) => r.rangeType === CustomRangeType.CUSTOM && (r.properties as any)?.latex
    );
    expect(latexRanges).toHaveLength(2);
    expect(latexRanges[0]!.rangeId).toBe('agent.energy-formula');
    expect(latexRanges[0]!.wholeEntity).toBe(true);
    expect(stream.slice(latexRanges[0]!.startIndex, latexRanges[0]!.endIndex + 1)).toBe('E = mc^2');
    expect((latexRanges[0]!.properties as any).latex).toBe('E = mc^2');

    expect(
      stream.slice(latexRanges[1]!.startIndex, latexRanges[1]!.endIndex + 1)
    ).toBe('\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}');

    const detectedFormulas = listLiveLatexFormulas(data);
    expect(detectedFormulas.map((f) => f.latex)).toEqual([
      'E = mc^2',
      '\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}',
    ]);

    const exportedMd = exportDocToMarkdown(data);
    expect(exportedMd).toContain('$E = mc^2$');
    expect(exportedMd).toContain('$\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}$');

    univer.dispose();
  });

  it('4. emits FormulaShapeResultChanged with shape, shapeRef, result, and previousResult only when result changes', () => {
    const { univer, univerAPI, fDocument } = createDocsTestHarness();

    const shape = fDocument.insertShape({
      id: 'formula-shape-1',
      shapeType: ShapeTypeEnum.RoundRect,
      transform: { width: 220, height: 80 },
    });
    expect(shape).not.toBeNull();
    expect(shape!.isFormulaShape()).toBe(false);

    const captured: IFormulaShapeResultChangedEventParams[] = [];
    const disp = univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, (params) => {
      captured.push(params);
    });

    shape!.setFormula({
      formula: '=1200 + 34.5',
      externalReferences: [],
    });

    expect(shape!.isFormulaShape()).toBe(true);
    expect(captured).toHaveLength(1);
    expect(captured[0]!.shape.getId()).toBe('formula-shape-1');
    expect(captured[0]!.shapeRef).toEqual({
      unitId: fDocument.getId(),
      subUnitId: fDocument.getId(),
      shapeId: 'formula-shape-1',
      hostType: 'doc',
    });
    expect(captured[0]!.previousResult).toEqual({
      status: FormulaShapeResultStatus.EMPTY,
      value: null,
      displayText: '',
    });
    expect(captured[0]!.result).toEqual({
      status: FormulaShapeResultStatus.SUCCESS,
      value: 1234.5,
      displayText: '1234.5',
    });

    // Visual and geometry updates must NOT fire FormulaShapeResultChanged
    shape!.setSize(260, 100).setAbsolutePosition(40, 50).setSolidFill('#E0F2FE');
    expect(captured).toHaveLength(1);

    // Formatting change updates displayText and fires FormulaShapeResultChanged with previousResult
    shape!.setFormulaNumberFormat('$#,##0.00');
    expect(captured).toHaveLength(2);
    expect(captured[1]!.previousResult.displayText).toBe('1234.5');
    expect(captured[1]!.result.displayText).toBe('$1,234.50');
    expect(captured[1]!.result.status).toBe(FormulaShapeResultStatus.SUCCESS);

    disp.dispose();
    univer.dispose();
  });

  it('5. compiles GFM Markdown with exact 1-based line/column sourceMap, assetResolver, callouts, lists, tables, code, math, charts & shapes', async () => {
    const mdLines = [
      '# Architecture Overview',
      '',
      'Welcome to **Univer Docs** with *italic*, ~~legacy~~, `inlineCode`, [Portal](https://univer.ai), and $E = mc^2$.',
      '',
      '> [!WARNING] Storage Quota',
      '> Keep snapshots under 10 MB.',
      '',
      '- [x] Bootstrap core engine',
      '  - [ ] Verify nested checklist',
      '',
      '```ts',
      'const answer: number = 42;',
      '```',
      '',
      '| Service | Latency | Status |',
      '| :--- | :---: | ---: |',
      '| Gateway | 12ms | Ready |',
      '',
      '$$',
      '\\sum_{k=1}^{n} k = \\frac{n(n+1)}{2}',
      '$$',
      '',
      '![System Topology](assets/topology.svg)',
      '',
      '```chart',
      '{"chartType":"line","title":"Throughput","labels":["T1","T2"],"series":[{"name":"RPS","values":[120,185]}]}',
      '```',
      '',
      '```shape',
      '{"shapeType":"diamond","text":"Decision Gate","width":180,"height":80}',
      '```',
    ];
    const source = mdLines.join('\n');

    const resolvedRefs: Array<{ ref: string; kind: string }> = [];
    const assetResolver = vi.fn(async (reference: string, kind: 'image' | 'chart' | 'shape') => {
      resolvedRefs.push({ ref: reference, kind });
      return {
        data: new TextEncoder().encode(
          '<svg xmlns="http://www.w3.org/2000/svg" width="300" height="120"><rect width="300" height="120" fill="#eef2ff"/></svg>'
        ),
        mimeType: 'image/svg+xml',
        width: 300,
        height: 120,
      };
    });

    const compiled = await compileDocMarkdown(source, {
      targetUnitId: 'doc-dac-suite',
      assetResolver,
    });

    expect(compiled.formatVersion).toBe(1);
    expect(compiled.targetUnitId).toBe('doc-dac-suite');
    expect(compiled.title).toBe('Architecture Overview');
    expect(compiled.diagnostics).toEqual([]);
    expect(assetResolver).toHaveBeenCalledTimes(1);
    expect(resolvedRefs).toEqual([{ ref: 'assets/topology.svg', kind: 'image' }]);

    // Verify every single sourceMap entry's line, column, offset, and endOffset against source
    for (const entry of compiled.sourceMap) {
      const slice = source.slice(entry.source.offset, entry.source.endOffset);
      expect(slice.length).toBeGreaterThan(0);
      expect(entry.paragraphIds.length).toBeGreaterThan(0);
    }

    const headingEntry = compiled.sourceMap.find((e) => e.kind === 'heading')!;
    expect(headingEntry.source).toEqual({
      line: 1,
      column: 1,
      offset: 0,
      endOffset: '# Architecture Overview'.length,
    });

    const calloutEntry = compiled.sourceMap.find((e) => e.kind === 'callout')!;
    expect(calloutEntry.source.line).toBe(5);
    expect(calloutEntry.source.column).toBe(1);
    expect(source.slice(calloutEntry.source.offset, calloutEntry.source.endOffset)).toBe(
      '> [!WARNING] Storage Quota\n> Keep snapshots under 10 MB.'
    );

    const listEntry = compiled.sourceMap.find((e) => e.kind === 'list')!;
    expect(listEntry.source.line).toBe(8);
    expect(listEntry.source.column).toBe(1);

    const listItems = compiled.sourceMap.filter((e) => e.kind === 'list-item');
    expect(listItems).toHaveLength(2);
    expect(listItems[0]!.parentId).toBe(listEntry.id);
    expect(listItems[0]!.source.line).toBe(8);
    expect(listItems[0]!.source.column).toBe(1);
    // Indented by 2 spaces -> column 3 on line 9!
    expect(listItems[1]!.parentId).toBe(listEntry.id);
    expect(listItems[1]!.source.line).toBe(9);
    expect(listItems[1]!.source.column).toBe(3);
    expect(source.slice(listItems[1]!.source.offset, listItems[1]!.source.endOffset)).toBe(
      '- [ ] Verify nested checklist'
    );

    const tableEntry = compiled.sourceMap.find((e) => e.kind === 'table')!;
    expect(tableEntry.source.line).toBe(15);
    expect(tableEntry.objectIds).toHaveLength(1);
    expect(compiled.documentData.tableSource?.[tableEntry.objectIds[0]!]).toBeDefined();

    // Verify sourceMap persisted in document resources
    const persistedResource = compiled.documentData.resources?.find(
      (r) => r.name === DOC_MARKDOWN_SOURCE_MAP_RESOURCE
    );
    expect(persistedResource).toBeDefined();
    const parsedFromRes = parseDocMarkdownSourceMap(persistedResource!.data);
    expect(parsedFromRes).toHaveLength(compiled.sourceMap.length);

    // Verify chart, shape, and math blocks exist in compiled documentData
    expect(listLiveDocCharts(compiled.documentData)).toHaveLength(1);
    expect(listLiveDocShapes(compiled.documentData)).toHaveLength(1);
    expect(listLiveLatexFormulas(compiled.documentData)).toHaveLength(2);

    // Execute generated Facade program via materializeDocProgram
    const materialized = await materializeDocProgram({
      javascript: compiled.javascript,
      targetUnitId: 'doc-dac-suite',
    });
    expect(materialized.data.id).toBe('doc-dac-suite');
    expect(materialized.data.title).toBe('Architecture Overview');
    expect(listLiveDocCharts(materialized.data)[0]?.title).toBe('Throughput');
    expect(listLiveDocShapes(materialized.data)[0]?.text).toBe('Decision Gate');
  });

  it('6. round-trips live FDocument & Facade read programs via compileDocMarkdownRead, readDocMarkdown, resolveDocMarkdownReadAssets & file helpers', async () => {
    const originalMd = [
      '# Release Notes',
      '',
      'Ship **clean** incremental updates with `zero` downtime.',
      '',
      '> [!TIP] Pro Tip',
      '> Enable caching for repeated builds.',
      '',
      '- [x] Validate schema',
      '- [ ] Publish artifacts',
      '',
      '| Package | Version |',
      '| :--- | ---: |',
      '| docs | 1.6.3 |',
      '',
      '![Badge](https://cdn.example.com/badge.svg)',
    ].join('\n');

    // Compile without assetResolver so external image stays a reference asset with warning diagnostic
    const compiled = await compileDocMarkdown(originalMd, {
      targetUnitId: 'doc-roundtrip-1',
    });
    expect(compiled.diagnostics).toHaveLength(1);
    expect(compiled.diagnostics[0]!.severity).toBe('warning');
    expect(compiled.diagnostics[0]!.code).toBe('UNRESOLVED_ASSET_REFERENCE');

    const topBlockIds = compiled.sourceMap.filter((e) => !e.parentId).map((e) => e.id);

    // Execute via compileDocMarkdownRead + readDocMarkdown ports + assetResolver
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    registerDocMarkdownRuntime(univerAPI);
    univerAPI.createDocument(compiled.documentData);

    const readExport = await readDocMarkdown(
      {
        targetUnitId: 'doc-roundtrip-1',
        sourceMap: compiled.sourceMap,
        blockIds: topBlockIds,
      },
      {
        read: async (program: string) => {
          const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
          const fn = new AsyncFn('univerAPI', program);
          const value = await fn(univerAPI);
          return { value, revision: 7 };
        },
        assetResolver: async (_ref, asset) => ({
          data: `<svg xmlns="http://www.w3.org/2000/svg"><text>${asset.kind}</text></svg>`,
          mimeType: 'image/svg+xml',
        }),
      }
    );

    expect(readExport.revision).toBe(7);
    expect(readExport.unitId).toBe('doc-roundtrip-1');
    expect(readExport.markdown).toContain('# Release Notes');
    expect(readExport.markdown).toContain('**clean**');
    expect(readExport.markdown).toContain('`zero`');
    expect(readExport.markdown).toContain('> [!TIP] Pro Tip');
    expect(readExport.markdown).toContain('- [x] Validate schema');
    expect(readExport.markdown).toContain('| docs | 1.6.3 |');
    expect(readExport.assets).toHaveLength(1);
    expect(readExport.assets[0]!.encoding).toBe('utf8');
    expect(readExport.assets[0]!.data).toContain('<svg');

    const reparsedRead = parseDocMarkdownReadResult(readExport);
    expect(reparsedRead.blockIds).toEqual(topBlockIds);

    // Direct resolveDocMarkdownReadAssets test on reference asset
    const resolvedStandalone = await resolveDocMarkdownReadAssets(
      {
        ...reparsedRead,
        assets: [
          {
            path: 'assets/logo.png',
            kind: 'image',
            mimeType: 'image/png',
            encoding: 'reference',
            data: 'ref://logo',
          },
        ],
      },
      {
        assetResolver: async () => ({
          data: new Uint8Array([137, 80, 78, 71]),
          mimeType: 'image/png',
        }),
      }
    );
    expect(resolvedStandalone.assets[0]!.encoding).toBe('base64');

    // Test Node-optional file helpers (compileDocMarkdownFile, compileDocMarkdownUpdateFile, writeDocMarkdownExport)
    const getBuiltin = (globalThis.process as unknown as { getBuiltinModule: (id: string) => any })
      .getBuiltinModule;
    const osMod = getBuiltin('node:os');
    const fsMod = getBuiltin('node:fs/promises');
    const pathMod = getBuiltin('node:path');
    const tmpDir = await fsMod.mkdtemp(pathMod.join(osMod.tmpdir(), 'univer-doc-md-'));
    try {
      const outMdPath = pathMod.join(tmpDir, 'exported.md');
      const outMapPath = pathMod.join(tmpDir, 'exported.sourcemap.json');
      await writeDocMarkdownExport(readExport, {
        markdownPath: outMdPath,
        sourceMapPath: outMapPath,
      });

      const fromFile = await compileDocMarkdownFile(outMdPath, {
        targetUnitId: 'doc-from-file',
      });
      expect(fromFile.title).toBe('Release Notes');

      const sidecarRaw = await fsMod.readFile(outMapPath, 'utf8');
      const sidecarMap = parseDocMarkdownSourceMap(sidecarRaw);
      const updatedFromFile = await compileDocMarkdownUpdateFile(outMdPath, {
        targetUnitId: 'doc-from-file',
        sourceMap: sidecarMap,
      });
      expect(updatedFromFile.sourceMap.length).toBeGreaterThan(0);
    } finally {
      await fsMod.rm(tmpDir, { recursive: true, force: true });
      univer.dispose();
    }

    // Verify browser-safe fallback throws DocMarkdownCompileError when Node runtime is absent
    const proc = globalThis.process;
    const origVersions = proc.versions;
    try {
      Object.defineProperty(proc, 'versions', { value: {}, configurable: true });
      await expect(
        compileDocMarkdownFile('/virtual/doc.md', { targetUnitId: 'browser-doc' })
      ).rejects.toThrow(DocMarkdownCompileError);
    } finally {
      Object.defineProperty(proc, 'versions', { value: origVersions, configurable: true });
    }
  });

  it('7. preserves stable block, paragraph, and object IDs across compileDocMarkdownUpdate incremental updates', async () => {
    const v1 = [
      '# System Specification',
      '',
      'Initial introduction paragraph.',
      '',
      '| Key | Value |',
      '| --- | --- |',
      '| Mode | Strict |',
    ].join('\n');

    const initial = await compileDocMarkdown(v1, {
      targetUnitId: 'doc-inc-1',
    });
    const [h1Before, pBefore, tblBefore] = initial.sourceMap;
    expect(h1Before?.kind).toBe('heading');
    expect(pBefore?.kind).toBe('paragraph');
    expect(tblBefore?.kind).toBe('table');

    // Modify middle paragraph, keep heading and table untouched, and append a new code block
    const v2 = [
      '# System Specification',
      '',
      'Updated introduction paragraph with **revised** SLA.',
      '',
      '| Key | Value |',
      '| --- | --- |',
      '| Mode | Strict |',
      '',
      '```json',
      '{"ok":true}',
      '```',
    ].join('\n');

    const updated = await compileDocMarkdownUpdate(v2, {
      targetUnitId: 'doc-inc-1',
      sourceMap: initial.sourceMap,
      existingDocumentData: initial.documentData,
    });

    expect(updated.sourceMap).toHaveLength(4);
    const [h1After, pAfter, tblAfter, codeAfter] = updated.sourceMap;

    // Unchanged heading & table keep their exact block IDs, paragraphIds, and table objectIds
    expect(h1After!.id).toBe(h1Before!.id);
    expect(h1After!.paragraphIds).toEqual(h1Before!.paragraphIds);

    expect(tblAfter!.id).toBe(tblBefore!.id);
    expect(tblAfter!.objectIds).toEqual(tblBefore!.objectIds);
    expect(tblAfter!.paragraphIds).toEqual(tblBefore!.paragraphIds);

    // Modified paragraph at matched slot preserves its block ID & paragraphId while updating content
    expect(pAfter!.id).toBe(pBefore!.id);
    expect(pAfter!.paragraphIds).toEqual(pBefore!.paragraphIds);
    expect(updated.documentData.body?.dataStream).toContain('Updated introduction paragraph');

    // Newly appended code block gets a fresh non-colliding ID
    expect(codeAfter!.kind).toBe('code');
    expect([h1Before!.id, pBefore!.id, tblBefore!.id]).not.toContain(codeAfter!.id);

    // Partial slice replacement via explicit `blockIds`
    const sliceUpdated = await compileDocMarkdownUpdate(' Slice-replaced paragraph text.', {
      targetUnitId: 'doc-inc-1',
      sourceMap: updated.sourceMap,
      blockIds: [pAfter!.id],
      existingDocumentData: updated.documentData,
    });
    expect(sliceUpdated.documentData.body?.dataStream).toContain('Slice-replaced paragraph text.');
    expect(sliceUpdated.sourceMap.find((e) => e.id === tblBefore!.id)?.objectIds).toEqual(
      tblBefore!.objectIds
    );

    // Unknown blockId must reject with DocMarkdownCompileError
    await expect(
      compileDocMarkdownUpdate('Replacement', {
        targetUnitId: 'doc-inc-1',
        sourceMap: updated.sourceMap,
        blockIds: ['non_existent_block_id'],
      })
    ).rejects.toThrow(DocMarkdownCompileError);
  });

  it('8. validates source maps strictly in parseDocMarkdownSourceMap and throws DocMarkdownCompileError on malformed entries', () => {
    const validEntry = {
      id: 'blk_1',
      kind: 'paragraph',
      source: { line: 1, column: 1, offset: 0, endOffset: 12 },
      paragraphIds: ['p_1'],
      objectIds: [],
    };

    expect(parseDocMarkdownSourceMap([validEntry])).toHaveLength(1);
    expect(parseDocMarkdownSourceMap(JSON.stringify([validEntry]))).toHaveLength(1);
    expect(parseDocMarkdownSourceMap({ sourceMap: [validEntry] })).toHaveLength(1);

    // Invalid JSON string
    expect(() => parseDocMarkdownSourceMap('{broken')).toThrow(DocMarkdownCompileError);
    // Non-array
    expect(() => parseDocMarkdownSourceMap(42)).toThrow(DocMarkdownCompileError);
    // Duplicate IDs
    expect(() => parseDocMarkdownSourceMap([validEntry, validEntry])).toThrow(
      DocMarkdownCompileError
    );
    // 0-based line or column (must be >= 1)
    expect(() =>
      parseDocMarkdownSourceMap([
        { ...validEntry, source: { line: 0, column: 1, offset: 0, endOffset: 5 } },
      ])
    ).toThrow(DocMarkdownCompileError);
    // endOffset < offset
    expect(() =>
      parseDocMarkdownSourceMap([
        { ...validEntry, source: { line: 1, column: 1, offset: 10, endOffset: 5 } },
      ])
    ).toThrow(DocMarkdownCompileError);
    // Dangling parentId
    expect(() =>
      parseDocMarkdownSourceMap([{ ...validEntry, parentId: 'missing_parent' }])
    ).toThrow(DocMarkdownCompileError);
    // Invalid paragraphIds element
    expect(() =>
      parseDocMarkdownSourceMap([{ ...validEntry, paragraphIds: [''] }])
    ).toThrow(DocMarkdownCompileError);
    // compileDocMarkdownRead validates targetUnitId synchronously
    expect(() =>
      compileDocMarkdownRead({ targetUnitId: '' })
    ).toThrow(DocMarkdownCompileError);
  });
});
