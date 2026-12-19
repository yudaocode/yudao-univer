import { LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import { ComponentManager } from '@univerjs/ui';
import { UNIVER_PDF_SCHEMA } from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it } from 'vitest';
import {
  API_REFERENCE_FIND_MATCH_KINDS,
  API_REFERENCE_UNITS,
  ApiReferenceArtifactError,
  clearRegisteredServerScripts,
  ContentExecutionError,
  createDefaultBaseUnitData,
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  createDefaultSlideUnitData,
  createStandardApiReference,
  createStaticResourceCatalog,
  createUnitLayoutLint,
  createUnitPdfPrinter,
  DEFAULT_RESOURCE_PICKER_CONFIG,
  executeContentProgram,
  FUniverNodeRuntimeMixin,
  type IFormulaShapeResultChangedEventParams,
  IResourcePickerService,
  IResourcePreviewCacheService,
  type IResourceReference,
  isUnitLayoutLintError,
  isUnitPdfPrinterError,
  loadApiReferenceArtifact,
  mountResourcePickerModal,
  prepareContentExecutionProgram,
  registerServerScript,
  renderFindResults,
  renderShowResults,
  RESOURCE_PICKER_COMPONENT,
  RESOURCE_REFERENCE_MIME_TYPE,
  ResourcePicker,
  ResourcePickerService,
  ResourcePreviewCacheService,
  RESOURCES_UI_PLUGIN_CONFIG_KEY,
  RESOURCES_UI_PLUGIN_NAME,
  sanitizeResourceSvg,
  serializeApiReferenceArtifact,
  setServerScriptRemoteExecutor,
  UnitLayoutLintError,
  UnitPdfPrinterError,
  UniverResourcesUIPlugin,
} from '../index';

function findReactElementsInTree(
  node: React.ReactNode,
  predicate: (el: React.ReactElement<Record<string, any>>) => boolean
): Array<React.ReactElement<Record<string, any>>> {
  const matches: Array<React.ReactElement<Record<string, any>>> = [];
  const visit = (cur: React.ReactNode) => {
    if (!cur || typeof cur === 'boolean' || typeof cur === 'string' || typeof cur === 'number') {
      return;
    }
    if (Array.isArray(cur)) {
      for (const item of cur) visit(item);
      return;
    }
      if (React.isValidElement(cur)) {
      const typed = cur as React.ReactElement<Record<string, any>>;
      if (predicate(typed)) {
        matches.push(typed);
      }
      if (typed.props?.children) {
        visit(typed.props.children);
      }
    }
  };
  visit(node);
  return matches;
}

describe('v1.6.304 Runtime Server Script Bridge, ResourcePicker UI & Univer 1.6.3 Programmatic CLI SDK Parity', () => {
  afterEach(() => {
    clearRegisteredServerScripts();
    setServerScriptRemoteExecutor(null);
  });

  describe('1. FUniver.runOnServer SPI & FormulaShapeResultChanged Event Payload', () => {
    it('executes local registered server scripts, delegates to callback and HTTP remote executors, and rejects unconfigured calls', async () => {
      const univer = new Univer();
      const univerAPI = FUniver.newAPI(univer);

      expect(typeof univerAPI.runOnServer).toBe('function');
      expect(typeof FUniverNodeRuntimeMixin.prototype.runOnServer).toBe('function');

      // 1. Neither local handler nor remote endpoint -> descriptive Error
      await expect(univerAPI.runOnServer('unregistered.us', 'run')).rejects.toThrow(
        /No server script handler or remote executor configured/
      );

      // 2. Local host script handler registration & disposal
      const disposable = registerServerScript('billing.us', {
        ping: () => 'pong-direct',
        calculateInvoice: async (subtotal: number, taxRate: number) => ({
          subtotal,
          tax: Math.round(subtotal * taxRate * 100) / 100,
          grandTotal: Math.round(subtotal * (1 + taxRate) * 100) / 100,
        }),
      });

      const directStr = await univerAPI.runOnServer('billing.us', 'ping');
      expect(directStr).toBe('pong-direct');

      const serializedJson = await univerAPI.runOnServer('billing.us', 'calculateInvoice', 200, 0.13);
      expect(JSON.parse(serializedJson)).toEqual({
        subtotal: 200,
        tax: 26,
        grandTotal: 226,
      });

      // Missing function on registered script without remote fallback throws descriptive Error
      await expect(univerAPI.runOnServer('billing.us', 'missingFn')).rejects.toThrow(
        /does not expose function "missingFn"/
      );

      disposable.dispose();
      await expect(univerAPI.runOnServer('billing.us', 'ping')).rejects.toThrow(
        /No server script handler or remote executor/
      );

      // 3. Async callback remote executor
      setServerScriptRemoteExecutor(async (req) => ({
        handledBy: 'callback',
        script: req.scriptNameOrId,
        fn: req.func,
        sum: (req.params as number[]).reduce((a, b) => a + b, 0),
      }));

      const cbRes = await univerAPI.runOnServer('analytics.us', 'sumMetrics', 10, 25, 15);
      expect(JSON.parse(cbRes)).toEqual({
        handledBy: 'callback',
        script: 'analytics.us',
        fn: 'sumMetrics',
        sum: 50,
      });

      // 4. HTTP POST endpoint URL remote executor via FNetwork fetch implementation
      const capturedRequests: Array<{ url: string; method?: string; body: any }> = [];
      univerAPI.getNetwork().setFetchImplementation(async (url, init) => {
        const parsedBody = init?.body ? JSON.parse(String(init.body)) : null;
        capturedRequests.push({ url, method: init?.method, body: parsedBody });
        if (parsedBody?.func === 'failHttp') {
          return new Response('Internal Script Crash', { status: 500, statusText: 'Server Error' });
        }
        return new Response(
          JSON.stringify({
            result: { echoedScript: parsedBody.scriptNameOrId, args: parsedBody.params },
          }),
          {
            status: 200,
            headers: { 'Content-Type': 'application/json' },
          }
        );
      });

      setServerScriptRemoteExecutor('/universer-api/uniscript/execute');
      const httpRes = await univerAPI.runOnServer('etl-sync.us', 'transformRow', 'row-1', 99);
      expect(capturedRequests).toHaveLength(1);
      expect(capturedRequests[0]).toEqual({
        url: '/universer-api/uniscript/execute',
        method: 'POST',
        body: {
          scriptNameOrId: 'etl-sync.us',
          func: 'transformRow',
          params: ['row-1', 99],
        },
      });
      expect(JSON.parse(httpRes)).toEqual({
        echoedScript: 'etl-sync.us',
        args: ['row-1', 99],
      });

      await expect(univerAPI.runOnServer('etl-sync.us', 'failHttp')).rejects.toThrow(
        /HTTP 500/
      );

      univer.dispose();
    });

    it('delivers typed FormulaShapeResultChanged payload including shapeRef and previousResult', () => {
      const univer = new Univer();
      const univerAPI = FUniver.newAPI(univer);

      const received: IFormulaShapeResultChangedEventParams[] = [];
      const sub = univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, (params) => {
        received.push(params);
      });

      const payload: IFormulaShapeResultChangedEventParams = {
        shape: { getId: () => 'formula-shape-1', getFormula: () => '=SUM(A1:A5)' },
        shapeRef: {
          unitId: 'board-kpi-1',
          subUnitId: 'canvas',
          pageId: 'canvas',
          shapeId: 'formula-shape-1',
          hostType: 'board',
        },
        previousResult: {
          status: 'ready',
          formula: '=SUM(A1:A5)',
          value: 120,
          displayText: '$120.00',
        },
        result: {
          status: 'ready',
          formula: '=SUM(A1:A5)',
          value: 350,
          displayText: '$350.00',
        },
      };

      univerAPI.fireEvent(univerAPI.Event.FormulaShapeResultChanged, payload);
      expect(received).toHaveLength(1);
      expect(received[0].shapeRef).toEqual({
        unitId: 'board-kpi-1',
        subUnitId: 'canvas',
        pageId: 'canvas',
        shapeId: 'formula-shape-1',
        hostType: 'board',
      });
      expect(received[0].previousResult.displayText).toBe('$120.00');
      expect(received[0].result.displayText).toBe('$350.00');

      sub.dispose();
      univer.dispose();
    });
  });

  describe('2. sanitizeResourceSvg, ResourcePreviewCacheService, ResourcePickerService & ResourcePicker UI', () => {
    it('strips scripts, foreignObject, iframe, object, embed, on* handlers, and unsafe URLs while normalizing viewBox', () => {
      const dirtySvg = [
        '<svg width="48" height="32">',
        '<script>window.pwned = true;</script>',
        '<foreignObject><div>html injection</div></foreignObject>',
        '<iframe src="https://evil.example"></iframe>',
        '<object data="evil.swf"></object>',
        '<embed src="evil.svg" />',
        '<a href="javascript:alert(1)" xlink:href="vbscript:msgbox(1)">',
        '<rect x="2" y="2" width="44" height="28" onclick="stealCookies()" onload="bad()" style="background:url(javascript:evil)" fill="currentColor" />',
        '</a>',
        '</svg>',
      ].join('');

      const res = sanitizeResourceSvg(dirtySvg);
      expect(res.ok).toBe(true);
      if (res.ok) {
        expect(res.value).toBe(res.svg);
        expect(res.svg).not.toContain('<script');
        expect(res.svg).not.toContain('foreignObject');
        expect(res.svg).not.toContain('<iframe');
        expect(res.svg).not.toContain('<object');
        expect(res.svg).not.toContain('<embed');
        expect(res.svg).not.toContain('onclick');
        expect(res.svg).not.toContain('onload');
        expect(res.svg).not.toContain('javascript:');
        expect(res.svg).not.toContain('vbscript:');
        expect(res.svg).toContain('xmlns="http://www.w3.org/2000/svg"');
        expect(res.svg).toContain('viewBox="0 0 48 32"');
        expect(res.removedCount).toBeGreaterThanOrEqual(8);
        expect(res.diagnostics.length).toBeGreaterThanOrEqual(8);
      }

      // Error code checks
      const invalid = sanitizeResourceSvg('<div>not an svg</div>');
      expect(invalid.ok).toBe(false);
      if (!invalid.ok) expect(invalid.code).toBe('invalid-svg');

      const xxe = sanitizeResourceSvg('<!DOCTYPE svg [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><svg></svg>');
      expect(xxe.ok).toBe(false);
      if (!xxe.ok) expect(xxe.code).toBe('unsafe-svg');

      const tooLarge = sanitizeResourceSvg(`<svg>${'a'.repeat(1024)}</svg>`, { maxBytes: 256 });
      expect(tooLarge.ok).toBe(false);
      if (!tooLarge.ok) expect(tooLarge.code).toBe('svg-too-large');

      const tooComplex = sanitizeResourceSvg(
        `<svg>${'<circle cx="1" cy="1" r="1"/>'.repeat(30)}</svg>`,
        { maxElements: 10 }
      );
      expect(tooComplex.ok).toBe(false);
      if (!tooComplex.ok) expect(tooComplex.code).toBe('svg-too-complex');
    });

    it('manages LRU preview caching, DI plugin registration, ResourcePickerService state, bilingual UI rendering, color tinting, and drag-and-drop payload', async () => {
      expect(RESOURCES_UI_PLUGIN_CONFIG_KEY).toBe('resources-ui.config');
      expect(RESOURCES_UI_PLUGIN_NAME).toBe('UNIVER_RESOURCES_UI_PLUGIN');
      expect(RESOURCE_REFERENCE_MIME_TYPE).toBe('application/x-univer-resource-reference');
      expect(RESOURCE_PICKER_COMPONENT).toBe('resources-ui.picker');
      expect(DEFAULT_RESOURCE_PICKER_CONFIG.columnMinWidth).toBeGreaterThan(0);

      // 1. ResourcePreviewCacheService LRU eviction & color tinting
      const cache = new ResourcePreviewCacheService(2);
      const catalog = createStaticResourceCatalog();
      const allItems = catalog.searchResources();
      expect(allItems.length).toBeGreaterThanOrEqual(4);

      const p1 = cache.resolvePreview(allItems[0], '#059669');
      expect(p1.dataUrl.startsWith('data:image/svg+xml;base64,')).toBe(true);
      expect(p1.svg).toContain('#059669');
      cache.resolvePreview(allItems[1], '#2563EB');
      expect(cache.size).toBe(2);

      // Touch p1 so allItems[1] becomes least-recently-used
      expect(cache.get({ packId: allItems[0].packId, itemId: allItems[0].id, uri: p1.color ? `${allItems[0].uri}?color=%23059669` : allItems[0].uri, color: '#059669' })).toBeDefined();
      cache.resolvePreview(allItems[2], '#DC2626');
      expect(cache.size).toBe(2);
      expect(cache.get({ packId: allItems[1].packId, itemId: allItems[1].id, uri: `${allItems[1].uri}?color=%232563EB`, color: '#2563EB' })).toBeUndefined();
      cache.clear();
      expect(cache.size).toBe(0);

      // 2. UniverResourcesUIPlugin DI registration
      const univer = new Univer();
      univer.registerPlugin(UniverResourcesUIPlugin);
      const injector = univer.__getInjector();
      expect(injector.has(IResourcePreviewCacheService)).toBe(true);
      expect(injector.has(IResourcePickerService)).toBe(true);
      expect(injector.has(ComponentManager)).toBe(true);
      expect(injector.get(ComponentManager).get(RESOURCE_PICKER_COMPONENT)).toBe(ResourcePicker);

      const pickerSvc = injector.get(IResourcePickerService);
      expect(pickerSvc).toBeInstanceOf(ResourcePickerService);

      const states: boolean[] = [];
      const openSub = pickerSvc.isOpen$.subscribe((v) => states.push(v));
      let selectedFromService: IResourceReference | null = null;
      const session = pickerSvc.open({
        initialQuery: 'gateway',
        initialColor: '#7C3AED',
        onSelect: (ref) => {
          selectedFromService = ref;
        },
      });
      expect(session.query).toBe('gateway');
      pickerSvc.setTag('architecture');
      expect(pickerSvc.getActiveSession()?.tag).toBe('architecture');

      // Closed picker returns empty markup; open session renders matching sanitized cards
      const openServiceHtml = renderToStaticMarkup(
        React.createElement(ResourcePicker, { pickerService: pickerSvc, catalog })
      );
      expect(openServiceHtml).toContain('data-testid="resource-picker-modal"');
      expect(openServiceHtml).toContain('data-testid="resource-picker-item"');
      expect(openServiceHtml).toContain('#7C3AED');

      session.select({
        packId: 'vector-icons',
        itemId: 'api-gateway-node',
        uri: '#resource=vector-icons/api-gateway-node?color=%237C3AED',
        color: '#7C3AED',
      });
      expect(selectedFromService).not.toBeNull();
      expect(pickerSvc.getActiveSession()).toBeNull();

      const closedServiceHtml = renderToStaticMarkup(
        React.createElement(ResourcePicker, { pickerService: pickerSvc, catalog })
      );
      expect(closedServiceHtml).toBe('');
      openSub.unsubscribe();

      // 3. Drag-and-drop MIME payload & onDragEnd callback on rendered ResourcePicker item
      const dragEvents: Array<{ reference: IResourceReference; cancelled: boolean }> = [];
      let renderedTree: React.ReactElement | null = null;
      const PickerTreeInspector: React.FC = () => {
        renderedTree = ResourcePicker({
          catalog,
          locale: 'en-US',
          initialColor: '#059669',
          onDragEnd: (evt) =>
            dragEvents.push({ reference: evt.reference, cancelled: evt.cancelled }),
        });
        return renderedTree;
      };
      const enHtml = renderToStaticMarkup(React.createElement(PickerTreeInspector));
      expect(enHtml).toContain('Vector Stencil &amp; Icon Library');
      const itemNodes = findReactElementsInTree(
        renderedTree,
        (el) => el.props?.['data-testid'] === 'resource-picker-item'
      );
      expect(itemNodes.length).toBeGreaterThan(0);

      const transferred = new Map<string, string>();
      itemNodes[0].props.onDragStart({
        dataTransfer: {
          setData: (mime: string, val: string) => transferred.set(mime, val),
        },
      });
      expect(transferred.has(RESOURCE_REFERENCE_MIME_TYPE)).toBe(true);
      const parsedMimeRef = JSON.parse(transferred.get(RESOURCE_REFERENCE_MIME_TYPE)!) as IResourceReference;
      expect(parsedMimeRef.uri).toContain('#resource=');
      expect(parsedMimeRef.color).toBe('#059669');
      expect(parsedMimeRef.svg).toContain('#059669');

      itemNodes[0].props.onDragEnd({
        clientX: 320,
        clientY: 180,
        dataTransfer: { dropEffect: 'copy' },
      });
      expect(dragEvents).toHaveLength(1);
      expect(dragEvents[0].cancelled).toBe(false);
      expect(dragEvents[0].reference.uri).toBe(parsedMimeRef.uri);

      // 4. Imperative mountResourcePickerModal bilingual & filter workflow
      const modal = mountResourcePickerModal({
        catalog,
        locale: 'zh-CN',
      });
      expect(renderToStaticMarkup(modal.getElement())).toContain('矢量图形与图标资源库');
      modal.setLocale('en-US');
      expect(renderToStaticMarkup(modal.getElement())).toContain(
        'Vector Stencil &amp; Icon Library'
      );
      modal.setRegistry('builtin-icons');
      modal.setGroup('vector-icons');
      modal.setQuery('Database');
      modal.setColor('#2563EB');
      expect(modal.getState().filteredCount).toBe(1);
      const confirmed = modal.confirm();
      expect(confirmed?.itemId).toBe('database-cluster');
      expect(confirmed?.color).toBe('#2563EB');
      expect(await modal.promise).toEqual(confirmed);

      univer.dispose();
    });
  });

  describe('3. Univer 1.6.3 unit-pdf-printer across all 6 unit types', () => {
    it('prints valid %PDF- bytes with accurate pageCount for sheet, doc, slide, base, board, and pdf units', async () => {
      const printer = createUnitPdfPrinter();

      const sheetSnapshot = {
        id: 'wb-print-1',
        name: 'Quarterly Revenue',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Revenue',
            cellData: {
              0: { 0: { v: 'Quarter' }, 1: { v: 'ARR' } },
              1: { 0: { v: 'Q1' }, 1: { v: 120000 } },
              2: { 0: { v: 'Q2' }, 1: { v: 155000 } },
            },
          },
        },
      };

      const docSnapshot = {
        id: 'doc-print-1',
        title: 'Architecture Charter',
        body: {
          dataStream: 'Univer Enterprise Architecture Charter\r\nSection 1: Overview\r\n',
          paragraphs: [
            { startIndex: 38, paragraphId: 'p1' },
            { startIndex: 59, paragraphId: 'p2' },
          ],
          sectionBreaks: [{ startIndex: 60, sectionId: 'sec1' }],
        },
      };

      const slideSnapshot = createDefaultSlideUnitData({
        id: 'slide-print-1',
        name: 'Boardroom Deck',
      });

      const baseSnapshot = createDefaultBaseUnitData({
        id: 'base-print-1',
        name: 'Sprint Roadmap Base',
      });

      const boardSnapshot = createDefaultBoardUnitData({
        id: 'board-print-1',
        name: 'System Topology Board',
      });
      const node1 = createDefaultBoardElement('shape', {
        id: 'b-node-1',
        x: 60,
        y: 60,
        width: 140,
        height: 64,
        text: 'Ingress',
      });
      boardSnapshot.elements[node1.id] = node1;
      boardSnapshot.elementOrder.push(node1.id);

      const pdfSnapshot = {
        schema: UNIVER_PDF_SCHEMA,
        id: 'pdf-print-1',
        name: 'Invoice Template',
        document: {
          pageSize: { width: 595.28, height: 841.89, preset: 'A4' as const },
          pageOrder: ['p1', 'p2'],
          pages: {
            p1: { id: 'p1', title: 'Page 1' },
            p2: { id: 'p2', title: 'Page 2' },
          },
        },
        editState: {
          elementsByPage: { p1: {}, p2: {} },
          elementOrderByPage: { p1: [], p2: [] },
        },
      };

      const cases = [
        { unitType: UniverInstanceType.UNIVER_SHEET, expectedType: 'sheet', unitData: sheetSnapshot },
        { unitType: 'doc', expectedType: 'doc', unitData: docSnapshot },
        { unitType: 'slide', expectedType: 'slide', unitData: slideSnapshot },
        { unitType: 'base', expectedType: 'base', unitData: baseSnapshot },
        { unitType: 'board', expectedType: 'board', unitData: boardSnapshot },
        { unitType: 'pdf', expectedType: 'pdf', unitData: pdfSnapshot, minPages: 2 },
      ] as const;

      for (const item of cases) {
        const res = await printer.print({
          unitType: item.unitType,
          unitData: item.unitData,
        });
        expect(res.unitType).toBe(item.expectedType);
        expect(res.mediaType).toBe('application/pdf');
        expect(res.mimeType).toBe('application/pdf');
        expect(res.bytes).toBeInstanceOf(Uint8Array);
        expect(res.pdfBytes).toBe(res.bytes);
        expect(new TextDecoder('ascii').decode(res.bytes.subarray(0, 5))).toBe('%PDF-');
        expect(res.pageCount).toBeGreaterThanOrEqual('minPages' in item ? item.minPages : 1);
      }

      // Typed error handling
      await expect(
        printer.print({ unitType: 'hologram' as any, unitData: {} })
      ).rejects.toSatisfy((err: unknown) => {
        return isUnitPdfPrinterError(err) && err.code === 'UNSUPPORTED_UNIT_TYPE';
      });

      await expect(
        printer.print({ unitType: 'sheet', unitData: null as any })
      ).rejects.toSatisfy((err: unknown) => {
        return err instanceof UnitPdfPrinterError && err.code === 'INVALID_INPUT';
      });

      const cappedPrinter = createUnitPdfPrinter({ maxPages: 1 });
      await expect(
        cappedPrinter.print({ unitType: 'pdf', unitData: pdfSnapshot })
      ).rejects.toSatisfy((err: unknown) => {
        return isUnitPdfPrinterError(err) && err.code === 'MAX_PAGES_EXCEEDED';
      });
    });
  });

  describe('4. Univer 1.6.3 unit-layout-lint on Slide & Board fixtures', () => {
    it('detects text-off-page, text-escapes-container, and text-overlaps-text on Slides and connector/node/container issues + layout plan on Boards', async () => {
      const linter = createUnitLayoutLint();

      // 4A. Slide layout lint fixture
      const deck = createDefaultSlideUnitData({ id: 'deck-lint-1', name: 'Lint Deck' });
      const firstSlideId = deck.slideOrder[0];
      deck.slides[firstSlideId].elements = {
        offPageText: {
          id: 'offPageText',
          type: 'text',
          x: 900,
          y: 510,
          width: 180,
          height: 50,
          text: 'Overflowing Slide Edge Text',
          fontSize: 22,
        } as any,
        tightShape: {
          id: 'tightShape',
          type: 'shape',
          shapeType: 'rect',
          x: 60,
          y: 60,
          width: 90,
          height: 28,
          fillColor: '#eff6ff',
          text: 'Long paragraph text that definitely escapes this tiny 28pt tall container shape box',
          fontSize: 16,
        } as any,
        overlapA: {
          id: 'overlapA',
          type: 'text',
          x: 320,
          y: 220,
          width: 240,
          height: 44,
          text: 'Overlapping Headline Alpha',
          fontSize: 24,
        } as any,
        overlapB: {
          id: 'overlapB',
          type: 'text',
          x: 330,
          y: 226,
          width: 240,
          height: 44,
          text: 'Overlapping Headline Beta',
          fontSize: 24,
        } as any,
      };
      deck.slides[firstSlideId].elementOrder = ['offPageText', 'tightShape', 'overlapA', 'overlapB'];

      const slideReport = await linter.lint({
        unitType: 'slide',
        unitData: deck,
      });
      expect(slideReport.kind).toBe('unit-layout-lint');
      expect(slideReport.unitType).toBe('slide');
      if (slideReport.unitType === 'slide') {
        const rulesHit = new Set(slideReport.findings.map((f) => f.rule));
        expect(rulesHit.has('text-off-page')).toBe(true);
        expect(rulesHit.has('text-escapes-container')).toBe(true);
        expect(rulesHit.has('text-overlaps-text')).toBe(true);

        const overlapFinding = slideReport.findings.find((f) => f.rule === 'text-overlaps-text');
        expect(overlapFinding?.overlapRatio).toBeGreaterThan(0);
        expect(overlapFinding?.other?.id).toBeDefined();
        expect(overlapFinding?.text.ink.width).toBeGreaterThan(0);
      }

      // 4B. Board layout lint fixture (overlapping nodes, container escape, connector crossing)
      const board = createDefaultBoardUnitData({ id: 'board-lint-1', name: 'Lint Board' });
      const frame = createDefaultBoardElement('frame', {
        id: 'frame-1',
        x: 40,
        y: 40,
        width: 260,
        height: 180,
        title: 'Cluster Frame',
      });
      const escapedChild = {
        ...createDefaultBoardElement('shape', {
          id: 'node-escaped',
          x: 220,
          y: 80,
          width: 140,
          height: 60,
          text: 'Escaped Service',
        }),
        frameId: 'frame-1',
      };
      const overlapNode1 = createDefaultBoardElement('shape', {
        id: 'node-ov-1',
        x: 460,
        y: 80,
        width: 130,
        height: 70,
        text: 'Service A',
      });
      const overlapNode2 = createDefaultBoardElement('shape', {
        id: 'node-ov-2',
        x: 500,
        y: 100,
        width: 130,
        height: 70,
        text: 'Service B',
      });
      const srcNode = createDefaultBoardElement('shape', {
        id: 'conn-src',
        x: 80,
        y: 340,
        width: 100,
        height: 60,
        text: 'Source',
      });
      const obstacleNode = createDefaultBoardElement('shape', {
        id: 'conn-obstacle',
        x: 260,
        y: 340,
        width: 100,
        height: 60,
        text: 'Middle Obstacle',
      });
      const dstNode = createDefaultBoardElement('shape', {
        id: 'conn-dst',
        x: 440,
        y: 340,
        width: 100,
        height: 60,
        text: 'Target',
      });
      const crossingConnector = createDefaultBoardElement('connector', {
        id: 'conn-cross-1',
        x: 180,
        y: 370,
        width: 260,
        height: 1,
        routeStyle: 'straight',
        from: { elementId: 'conn-src', port: 'right' },
        to: { elementId: 'conn-dst', port: 'left' },
      } as any);

      for (const el of [
        frame,
        escapedChild,
        overlapNode1,
        overlapNode2,
        srcNode,
        obstacleNode,
        dstNode,
        crossingConnector,
      ]) {
        board.elements[el.id] = el as any;
        board.elementOrder.push(el.id);
      }
      board.frameOrder.push('frame-1');

      const boardReport = await linter.lint({
        unitType: 'board',
        unitData: board,
        mode: 'both',
        includeLabelPlan: true,
        includePortPlan: true,
        textPlanElementIds: ['node-escaped'],
        textPlanMaximumWidthGrowth: 1.6,
      });

      expect(boardReport.unitType).toBe('board');
      if (boardReport.unitType === 'board') {
        expect(boardReport.status).toBe('findings');
        expect(boardReport.snapshotHash).toMatch(/^board-[0-9a-f]{8}$/);
        const boardRules = new Set(boardReport.findings.map((f) => f.rule));
        expect(boardRules.has('overlapping-nodes')).toBe(true);
        expect(boardRules.has('container-bounds-escape')).toBe(true);
        expect(boardRules.has('connector-crosses-element')).toBe(true);
        expect(boardReport.analyses[0].plan?.moves.length).toBeGreaterThanOrEqual(3);
        expect(boardReport.analyses[0].portPlan).toBeDefined();
      }

      await expect(
        linter.lint({ unitType: 'sheet' as any, unitData: {} as any })
      ).rejects.toSatisfy((err: unknown) => {
        return isUnitLayoutLintError(err) && err instanceof UnitLayoutLintError && err.code === 'INVALID_INPUT';
      });
    });
  });

  describe('5. Univer 1.6.3 api-reference catalog find, show, artifact loading & rendering', () => {
    it('indexes all 6 units and 20 Facade symbols, renders results, and validates serialized artifacts', () => {
      expect(API_REFERENCE_UNITS).toEqual(['sheet', 'slide', 'doc', 'base', 'board', 'pdf']);
      expect(API_REFERENCE_FIND_MATCH_KINDS).toContain('method');
      expect(API_REFERENCE_FIND_MATCH_KINDS).toContain('enum');

      const apiRef = createStandardApiReference();

      const findRes = apiRef.find({
        terms: ['runOnServer', 'PivotChart', 'Dashboard'],
        limit: 8,
      });
      expect(findRes).toHaveLength(3);
      expect(findRes[0].matches.some((m) => m.label === 'FUniver.runOnServer')).toBe(true);
      expect(findRes[1].matches.some((m) => m.label.includes('PivotChart'))).toBe(true);
      expect(findRes[2].matches.some((m) => m.label.includes('Dashboard'))).toBe(true);

      const findRendered = renderFindResults(findRes);
      expect(findRendered).toContain('FUniver.runOnServer');
      expect(findRendered).toContain('FSheetPivotChart');

      const requiredSymbols = [
        'FUniver',
        'FWorkbook',
        'FWorksheet',
        'FRange',
        'FSheetChart',
        'FPivotTable',
        'FSheetPivotChart',
        'FSheetSlicer',
        'FDocument',
        'FBase',
        'FBaseTable',
        'FBaseDashboard',
        'FPresentation',
        'FSlide',
        'FBoard',
        'FPdf',
        'FCollaboration',
        'FEmbed',
        'Enum',
        'Event',
        'FUniver.runOnServer',
        'IFormulaShapeResultChangedEventParams.previousResult',
        'FWorkbook.nonExistentMethod',
      ];
      const shown = apiRef.show(requiredSymbols);
      expect(shown).toHaveLength(requiredSymbols.length);
      for (let i = 0; i < requiredSymbols.length - 1; i++) {
        expect(shown[i].status).toBe('found');
      }
      const missingRes = shown[shown.length - 1];
      expect(missingRes.status).toBe('not-found');

      const showRendered = renderShowResults(shown);
      expect(showRendered).toContain('### FSheetPivotChart');
      expect(showRendered).toContain('### FBaseDashboard');
      expect(showRendered).toContain('Not found (member): "FWorkbook.nonExistentMethod"');

      // Artifact round-trip & validation error
      const serialized = serializeApiReferenceArtifact(apiRef);
      const reloaded = loadApiReferenceArtifact(serialized);
      expect(reloaded.show(['FSheetSlicer'])[0].status).toBe('found');

      expect(() => loadApiReferenceArtifact('not-valid-json')).toThrow(ApiReferenceArtifactError);
      expect(() => loadApiReferenceArtifact(JSON.stringify({ formatVersion: 99 }))).toThrow(
        ApiReferenceArtifactError
      );
    });
  });

  describe('6. yudao:content-execution@1.6.3 read-only guard & write execution', () => {
    it('validates reserved bindings, aborts write mutations in read mode with read-only-violation, and executes mutations in write mode', async () => {
      // Reserved binding & unitType validation
      expect(() =>
        prepareContentExecutionProgram({
          unitId: 'wb-1',
          unitType: 'sheet',
          code: 'const univerAPI = {}; return univerAPI;',
        })
      ).toThrowError(
        expect.objectContaining({
          name: 'ContentExecutionError',
          code: 'CONTENT_EXECUTION_RESERVED_BINDING',
        })
      );

      expect(() =>
        prepareContentExecutionProgram({
          unitId: 'wb-1',
          unitType: 'unknown-unit' as any,
          code: 'return 1;',
        })
      ).toThrowError(
        expect.objectContaining({
          code: 'CONTENT_EXECUTION_UNIT_TYPE_UNSUPPORTED',
        })
      );

      // Live Univer workbook execution
      const univer = new Univer({
        locale: LocaleType.EN_US,
        locales: {
          [LocaleType.EN_US]: {},
        },
      });
      univer.registerPlugin(UniverFormulaEnginePlugin);
      univer.registerPlugin(UniverSheetsPlugin);
      const univerAPI = FUniver.newAPI(univer);

      univerAPI.createWorkbook({
        id: 'wb-exec-1',
        name: 'Execution Sheet',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Main',
            cellData: {
              0: { 0: { v: 'InitialValue' }, 1: { v: 100 } },
            },
          },
        },
      });

      // 1. Read-only mode succeeds when strictly reading
      const readRes = await executeContentProgram(univerAPI, {
        unitId: 'wb-exec-1',
        unitType: 'sheet',
        mode: 'read',
        code: [
          'const sheet = univerAPI.getActiveWorkbook().getActiveSheet();',
          'return { a1: sheet.getRange("A1").getValue(), b1: sheet.getRange("B1").getValue() };',
        ].join('\n'),
      });
      expect(readRes.mode).toBe('read');
      expect(readRes.mutated).toBe(false);
      expect(readRes.value).toEqual({ a1: 'InitialValue', b1: 100 });

      // 2. Read-only mode intercepts ICommandService write command and aborts BEFORE mutation!
      await expect(
        executeContentProgram(univerAPI, {
          unitId: 'wb-exec-1',
          unitType: 'sheet',
          mode: 'read',
          code: [
            'const sheet = univerAPI.getActiveWorkbook().getActiveSheet();',
            'sheet.getRange("A1").setValue("TAMPERED");',
            'return sheet.getRange("A1").getValue();',
          ].join('\n'),
        })
      ).rejects.toSatisfy((err: unknown) => {
        return err instanceof ContentExecutionError && err.code === 'read-only-violation';
      });

      // Verify cell A1 remained untouched after read-only rejection
      expect(
        univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A1').getValue()
      ).toBe('InitialValue');

      // 3. Read-only mode also blocks top-level unit creation
      await expect(
        executeContentProgram(univerAPI, {
          mode: 'read',
          code: 'univerAPI.createWorkbook({ id: "unauthorized-wb" });',
        })
      ).rejects.toSatisfy((err: unknown) => {
        return err instanceof ContentExecutionError && err.code === 'read-only-violation';
      });

      // 4. Write mode permits Facade command mutations and reports executedCommands
      const preparedWrite = prepareContentExecutionProgram({
        unitId: 'wb-exec-1',
        unitType: 'sheet',
        code: [
          'const sheet = univerAPI.getActiveWorkbook().getActiveSheet();',
          'sheet.getRange("A1").setValue("ApprovedWrite");',
          'sheet.getRange("B1").setValue(250);',
          'return { a1: sheet.getRange("A1").getValue(), b1: sheet.getRange("B1").getValue() };',
        ].join('\n'),
      });

      const writeRes = await executeContentProgram(univerAPI, {
        program: preparedWrite,
        mode: 'write',
      });
      expect(writeRes.mode).toBe('write');
      expect(writeRes.mutated).toBe(true);
      expect(writeRes.executedCommands.length).toBeGreaterThan(0);
      expect(writeRes.value).toEqual({ a1: 'ApprovedWrite', b1: 250 });
      expect(
        univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A1').getValue()
      ).toBe('ApprovedWrite');

      univer.dispose();
    });
  });
});
