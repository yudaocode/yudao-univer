import {
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { IRenderManagerService, UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { SetWorksheetActiveOperation, UniverSheetsPlugin } from '@univerjs/sheets';
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui';
import { connectInjector } from '@univerjs/ui';
import { ISheetTemplateService, UniverSheetsExtPlugin } from '@yudaocode/univer-sheets';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { Subject } from 'rxjs';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import {
  ISheetsUIFeatureService,
  SheetsUIFeatureService,
  zhCN,
} from '../index';
import { SheetInspectorPanel } from '../views/inspector/SheetInspectorPanel';
import { SheetRichOverlayHost } from '../views/overlay/SheetRichOverlayHost';

class MiniDomNode {
  nodeType: number;
  tagName: string;
  nodeName: string;
  namespaceURI = 'http://www.w3.org/1999/xhtml';
  ownerDocument: MiniDomDocument;
  parentNode: MiniDomNode | null = null;
  childNodes: MiniDomNode[] = [];
  attributes = new Map<string, string>();
  style: Record<string, any> = {};
  textValue = '';
  value = '';
  checked = false;
  selected = false;
  disabled = false;
  type = '';
  title = '';

  constructor(doc: MiniDomDocument, nodeType: number, tagName: string, text = '') {
    this.ownerDocument = doc;
    this.nodeType = nodeType;
    this.tagName = tagName.toUpperCase();
    this.nodeName = this.tagName;
    this.textValue = text;
  }

  get children(): MiniDomNode[] {
    return this.childNodes.filter((n) => n.nodeType === 1);
  }

  get options(): MiniDomNode[] {
    return this.children.filter((n) => n.tagName === 'OPTION');
  }

  get firstChild(): MiniDomNode | null {
    return this.childNodes[0] ?? null;
  }

  get nextSibling(): MiniDomNode | null {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx >= 0 ? (this.parentNode.childNodes[idx + 1] ?? null) : null;
  }

  get textContent(): string {
    if (this.nodeType === 3) return this.textValue;
    return this.childNodes.map((c) => c.textContent).join('');
  }

  set textContent(val: string) {
    if (this.nodeType === 3) {
      this.textValue = String(val ?? '');
      return;
    }
    this.childNodes = [];
    if (val) this.appendChild(this.ownerDocument.createTextNode(String(val)));
  }

  set nodeValue(val: string | null) {
    this.textValue = val ?? '';
  }

  get nodeValue(): string | null {
    return this.nodeType === 3 ? this.textValue : null;
  }

  appendChild(child: MiniDomNode): MiniDomNode {
    if (child.parentNode) child.parentNode.removeChild(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }

  removeChild(child: MiniDomNode): MiniDomNode {
    const idx = this.childNodes.indexOf(child);
    if (idx >= 0) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
    }
    return child;
  }

  insertBefore(newNode: MiniDomNode, refNode: MiniDomNode | null): MiniDomNode {
    if (!refNode) return this.appendChild(newNode);
    if (newNode.parentNode) newNode.parentNode.removeChild(newNode);
    const idx = this.childNodes.indexOf(refNode);
    newNode.parentNode = this;
    if (idx >= 0) this.childNodes.splice(idx, 0, newNode);
    else this.childNodes.push(newNode);
    return newNode;
  }

  setAttribute(name: string, val: string): void {
    this.attributes.set(name, String(val));
  }

  getAttribute(name: string): string | null {
    return this.attributes.get(name) ?? null;
  }

  removeAttribute(name: string): void {
    this.attributes.delete(name);
  }

  hasAttribute(name: string): boolean {
    return this.attributes.has(name);
  }

  addEventListener(): void {}
  removeEventListener(): void {}

  click(shiftKey = false): void {
    const props = getReactProps(this);
    props?.onClick?.({
      shiftKey,
      stopPropagation: () => {},
      preventDefault: () => {},
      currentTarget: this,
      target: this,
    });
  }

  focus(): void {}
}

class MiniDomDocument {
  nodeType = 9;
  documentElement: MiniDomNode;
  body: MiniDomNode;
  activeElement: MiniDomNode | null = null;
  defaultView: any = null;

  constructor() {
    this.documentElement = new MiniDomNode(this, 1, 'html');
    this.body = new MiniDomNode(this, 1, 'body');
    this.documentElement.appendChild(this.body);
  }

  createElement(tag: string): MiniDomNode {
    return new MiniDomNode(this, 1, tag);
  }

  createElementNS(ns: string, tag: string): MiniDomNode {
    const el = new MiniDomNode(this, 1, tag);
    el.namespaceURI = ns;
    return el;
  }

  createTextNode(text: string): MiniDomNode {
    return new MiniDomNode(this, 3, '#text', text);
  }

  createComment(text: string): MiniDomNode {
    return new MiniDomNode(this, 8, '#comment', text);
  }

  addEventListener(): void {}
  removeEventListener(): void {}
}

function getReactProps(node: MiniDomNode): Record<string, any> | undefined {
  const key = Object.keys(node).find((k) => k.startsWith('__reactProps$'));
  return key ? (node as Record<string, any>)[key] : undefined;
}

function queryByTestId(root: MiniDomNode, testId: string): MiniDomNode | null {
  if (root.nodeType === 1 && root.getAttribute('data-testid') === testId) {
    return root;
  }
  for (const child of root.childNodes) {
    const hit = queryByTestId(child, testId);
    if (hit) return hit;
  }
  return null;
}

function queryAllByTestIdPrefix(root: MiniDomNode, prefix: string): MiniDomNode[] {
  const out: MiniDomNode[] = [];
  const visit = (n: MiniDomNode) => {
    if (n.nodeType === 1) {
      const tid = n.getAttribute('data-testid');
      if (tid && tid.startsWith(prefix)) out.push(n);
    }
    for (const c of n.childNodes) visit(c);
  };
  visit(root);
  return out;
}

function findButtonsByText(root: MiniDomNode, textPart: string): MiniDomNode[] {
  const out: MiniDomNode[] = [];
  const visit = (n: MiniDomNode) => {
    if (n.nodeType === 1 && n.tagName === 'BUTTON' && n.textContent.includes(textPart)) {
      out.push(n);
    }
    for (const c of n.childNodes) visit(c);
  };
  visit(root);
  return out;
}

function installMockCanvasRenderUnit(univer: Univer, unitId: string) {
  const injector = univer.__getInjector();
  const renderMgr = injector.get(IRenderManagerService);
  const created$ = new Subject<any>();
  const mockSkeleton = {
    rowHeaderWidth: 46,
    columnHeaderHeight: 24,
    getCellWithCoordByIndex: (r: number, c: number) => ({
      startX: 46 + c * 88,
      endX: 46 + (c + 1) * 88,
      startY: 24 + r * 24,
      endY: 24 + (r + 1) * 24,
      isMerged: false,
      isMergedMainCell: false,
      mergeInfo: { startX: 0, endX: 0, startY: 0, endY: 0 },
    }),
  };
  const mockRenderUnit = {
    unitId,
    engine: {
      getCanvasElement: () => ({
        getBoundingClientRect: () => ({ left: 0, top: 0, width: 1280, height: 800 }),
        addEventListener: () => {},
        removeEventListener: () => {},
      }),
      onTransformChange$: {
        subscribeEvent: () => ({ dispose: () => {}, unsubscribe: () => {} }),
      },
    },
    scene: {
      getAncestorScale: () => ({ scaleX: 1, scaleY: 1 }),
      getViewport: () => ({}),
      getViewportScrollXY: () => ({ x: 0, y: 0 }),
    },
    with: (token: unknown) => {
      if (token === SheetSkeletonManagerService) {
        return {
          getCurrentSkeleton: () => mockSkeleton,
          currentSkeleton$: new Subject(),
        };
      }
      return {
        validViewportScrollInfo$: new Subject(),
      };
    },
  };

  (renderMgr as any).getRenderUnitById = (id: string) =>
    id === unitId ? mockRenderUnit : undefined;
  (renderMgr as any).created$ = created$;
}

describe('v1.6.220 Interactive Slicer & Timeline Floating Cards + Inspector Controls', () => {
  const savedGlobals: Record<string, any> = {};

  beforeEach(() => {
    savedGlobals.IS_REACT_ACT_ENVIRONMENT = (globalThis as any).IS_REACT_ACT_ENVIRONMENT;
    savedGlobals.document = (globalThis as any).document;
    savedGlobals.window = (globalThis as any).window;
    savedGlobals.navigator = (globalThis as any).navigator;

    const doc = new MiniDomDocument();
    const win: Record<string, any> = {
      document: doc,
      navigator: { userAgent: 'node' },
      HTMLElement: MiniDomNode,
      HTMLIFrameElement: MiniDomNode,
      HTMLInputElement: MiniDomNode,
      HTMLSelectElement: MiniDomNode,
      Node: MiniDomNode,
      Event: class {},
      CustomEvent: class {},
      addEventListener: () => {},
      removeEventListener: () => {},
    };
    doc.defaultView = win;

    (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
    (globalThis as any).document = doc;
    (globalThis as any).window = win;
    Object.defineProperty(globalThis, 'navigator', {
      value: win.navigator,
      configurable: true,
      writable: true,
    });
  });

  afterEach(() => {
    (globalThis as any).IS_REACT_ACT_ENVIRONMENT = savedGlobals.IS_REACT_ACT_ENVIRONMENT;
    (globalThis as any).document = savedGlobals.document;
    (globalThis as any).window = savedGlobals.window;
    if (savedGlobals.navigator !== undefined) {
      Object.defineProperty(globalThis, 'navigator', {
        value: savedGlobals.navigator,
        configurable: true,
        writable: true,
      });
    }
  });

  it('renders interactive Slicer (>6 items search, multi-select pills, clear filter) and Timeline (YEAR/QUARTER/MONTH/DAY switcher + clickable buckets) cards in SheetRichOverlayHost', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);

    const injector = univer.__getInjector();
    injector.get(LocaleService).load({ [LocaleType.ZH_CN]: zhCN });
    injector.add([
      ISheetsUIFeatureService,
      {
        useFactory: () =>
          new SheetsUIFeatureService({
            datasetBinding: true,
            printTemplate: true,
            visualTab: true,
            analyticsTab: true,
          }),
      },
    ]);

    const cities = [
      ['Shanghai', '2026-01-12', 120],
      ['Beijing', '2026-02-15', 240],
      ['Shenzhen', '2026-04-10', 360],
      ['Guangzhou', '2026-05-19', 180],
      ['Hangzhou', '2026-07-08', 300],
      ['Chengdu', '2026-08-22', 210],
      ['Wuhan', '2026-10-14', 150],
      ['Nanjing', '2025-11-30', 190],
    ] as const;

    const cellData: Record<number, Record<number, any>> = {
      0: {
        0: { v: 'City', t: CellValueType.STRING },
        1: { v: 'OrderDate', t: CellValueType.STRING },
        2: { v: 'Amount', t: CellValueType.STRING },
      },
    };
    cities.forEach(([city, dt, amt], idx) => {
      cellData[idx + 1] = {
        0: { v: city, t: CellValueType.STRING },
        1: { v: dt, t: CellValueType.STRING },
        2: { v: amt, t: CellValueType.NUMBER },
      };
    });

    const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-overlay-v16220',
        name: 'Overlay Slicer Timeline Test',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Sheet1',
            rowCount: 30,
            columnCount: 10,
            cellData,
          } as any,
        },
      }
    );

    const unitId = workbook.getUnitId();
    installMockCanvasRenderUnit(univer, unitId);

    const tpl = injector.get(ISheetTemplateService);
    tpl.setTemplateMetadata(unitId, {
      slicers: [
        {
          id: 'sl_city',
          sheetId: 's1',
          title: '城市筛选',
          sourceRange: 'A1:C9',
          columnIndex: 0,
          columns: 2,
          left: 360,
          top: 40,
          width: 240,
          height: 180,
        },
      ],
      timelines: [
        {
          id: 'tl_date',
          sheetId: 's1',
          title: '订单时间轴',
          sourceRange: 'A1:C9',
          dateColumnIndex: 1,
          granularity: 'quarter',
          left: 360,
          top: 240,
          width: 320,
          height: 112,
        },
      ],
    });

    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const ConnectedOverlay = connectInjector(SheetRichOverlayHost, injector);
    const root = createRoot(container as unknown as Element);

    await act(async () => {
      root.render(React.createElement(ConnectedOverlay));
    });

    // 1. Slicer Card rendered with search input (>6 items = 8 items) and 8 member pills
    expect(queryByTestId(container, 'yudao-floating-slicer-card')).not.toBeNull();
    const searchInput = queryByTestId(container, 'yudao-slicer-search-input');
    expect(searchInput).not.toBeNull();
    expect(queryAllByTestIdPrefix(container, 'yudao-slicer-item-')).toHaveLength(8);

    // Search filter narrows visible pills to Hangzhou & Guangzhou
    await act(async () => {
      getReactProps(searchInput!)?.onChange?.({ target: { value: 'zhou' } });
    });
    const narrowed = queryAllByTestIdPrefix(container, 'yudao-slicer-item-');
    expect(narrowed.map((n) => n.getAttribute('data-testid'))).toEqual([
      'yudao-slicer-item-Guangzhou',
      'yudao-slicer-item-Hangzhou',
    ]);

    // Multi-select Guangzhou + Hangzhou via pill clicks -> dispatches `ApplySheetSlicerSelectionCommand`
    await act(async () => {
      queryByTestId(container, 'yudao-slicer-item-Guangzhou')!.click();
    });
    await act(async () => {
      queryByTestId(container, 'yudao-slicer-item-Hangzhou')!.click();
    });
    expect(tpl.getSlicerById(unitId, 'sl_city')?.selectedValues).toEqual([
      'Guangzhou',
      'Hangzhou',
    ]);
    // Row 1 (Shanghai) is hidden, Row 4 (Guangzhou) and Row 5 (Hangzhou) remain visible
    expect(workbook.save().sheets.s1.rowData?.[1]?.hd).toBe(1);
    expect(workbook.save().sheets.s1.rowData?.[4]?.hd ?? 0).toBe(0);
    expect(workbook.save().sheets.s1.rowData?.[5]?.hd ?? 0).toBe(0);

    // Clear Slicer filter via SVG clear-filter button
    const slicerClearBtn = queryByTestId(container, 'yudao-slicer-clear-btn')!;
    expect(slicerClearBtn.children[0]?.tagName).toBe('SVG');
    await act(async () => {
      slicerClearBtn.click();
    });
    expect(tpl.getSlicerById(unitId, 'sl_city')?.selectedValues).toBeUndefined();
    expect(workbook.save().sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);

    // 2. Timeline Card rendered with YEAR/QUARTER/MONTH/DAY switcher and clickable quarter buckets
    expect(queryByTestId(container, 'yudao-floating-timeline-card')).not.toBeNull();
    expect(queryByTestId(container, 'yudao-timeline-granularity-YEAR')).not.toBeNull();
    expect(queryByTestId(container, 'yudao-timeline-granularity-QUARTER')).not.toBeNull();
    expect(queryByTestId(container, 'yudao-timeline-granularity-MONTH')).not.toBeNull();
    expect(queryByTestId(container, 'yudao-timeline-granularity-DAY')).not.toBeNull();

    // Click `2026-Q1` bucket -> filters rows to Jan-Mar 2026 (rows 1 & 2 visible, rows 3..8 hidden)
    const q1BucketBtn = queryByTestId(container, 'yudao-timeline-bucket-2026-Q1')!;
    expect(q1BucketBtn).not.toBeNull();
    await act(async () => {
      q1BucketBtn.click();
    });
    expect(tpl.getTimelineById(unitId, 'tl_date')?.startDate).toBe('2026-01-01');
    expect(tpl.getTimelineById(unitId, 'tl_date')?.endDate).toBe('2026-03-31');
    expect(workbook.save().sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(workbook.save().sheets.s1.rowData?.[2]?.hd ?? 0).toBe(0);
    expect(workbook.save().sheets.s1.rowData?.[3]?.hd).toBe(1);

    // Switch granularity to YEAR -> buckets become `2025` & `2026`
    await act(async () => {
      queryByTestId(container, 'yudao-timeline-granularity-YEAR')!.click();
    });
    expect(tpl.getTimelineById(unitId, 'tl_date')?.granularity).toBe('year');
    expect(queryByTestId(container, 'yudao-timeline-bucket-2025')).not.toBeNull();
    expect(queryByTestId(container, 'yudao-timeline-bucket-2026')).not.toBeNull();

    // Clear timeline filter via SVG clear-filter button
    const timelineClearBtn = queryByTestId(container, 'yudao-timeline-clear-btn')!;
    await act(async () => {
      timelineClearBtn.click();
    });
    expect(tpl.getTimelineById(unitId, 'tl_date')?.startDate).toBeUndefined();
    expect(workbook.save().sheets.s1.rowData?.[3]?.hd ?? 0).toBe(0);

    await act(async () => {
      root.unmount();
    });
    univer.dispose();
  });

  it('creates Slicers, Date Timelines, Standalone Chart Sheets, and configures Pivot Show Values As from SheetInspectorPanel', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);

    const injector = univer.__getInjector();
    injector.get(LocaleService).load({ [LocaleType.ZH_CN]: zhCN });
    injector.add([
      ISheetsUIFeatureService,
      {
        useFactory: () =>
          new SheetsUIFeatureService({
            datasetBinding: true,
            printTemplate: true,
            visualTab: true,
            analyticsTab: true,
          }),
      },
    ]);

    const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-insp-v16220',
        name: 'Inspector Controls Workbook',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'DataSheet',
            rowCount: 20,
            columnCount: 8,
            cellData: {
              0: {
                0: { v: 'OrderDate', t: CellValueType.STRING },
                1: { v: 'Region', t: CellValueType.STRING },
                5: { v: 'Revenue', t: CellValueType.STRING },
              },
              1: {
                0: { v: '2026-01-10', t: CellValueType.STRING },
                1: { v: 'East', t: CellValueType.STRING },
                5: { v: 300, t: CellValueType.NUMBER },
              },
              2: {
                0: { v: '2026-04-12', t: CellValueType.STRING },
                1: { v: 'South', t: CellValueType.STRING },
                5: { v: 700, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
      }
    );

    const unitId = workbook.getUnitId();
    const tpl = injector.get(ISheetTemplateService);
    const cmdSvc = injector.get(ICommandService);

    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const ConnectedInspector = connectInjector(SheetInspectorPanel, injector);
    const root = createRoot(container as unknown as Element);

    await act(async () => {
      root.render(React.createElement(ConnectedInspector));
    });

    const analyticsTabBtn = findButtonsByText(
      container,
      zhCN.yudaoSheets.inspector.subTabAnalytics
    )[0];
    expect(analyticsTabBtn).toBeDefined();
    await act(async () => {
      analyticsTabBtn.click();
    });

    // 1. Create Slicer with `exclude` mode and 2 columns
    await act(async () => {
      getReactProps(queryByTestId(container, 'yudao-inspector-slicer-title')!)?.onChange?.({
        target: { value: '大区切片器' },
      });
      getReactProps(queryByTestId(container, 'yudao-inspector-slicer-mode')!)?.onChange?.({
        target: { value: 'exclude' },
      });
      getReactProps(queryByTestId(container, 'yudao-inspector-slicer-columns')!)?.onChange?.({
        target: { value: '2' },
      });
    });
    await act(async () => {
      queryByTestId(container, 'yudao-inspector-create-slicer-btn')!.click();
    });
    expect(tpl.getSlicers(unitId)).toHaveLength(1);
    expect(tpl.getSlicers(unitId)[0]).toMatchObject({
      title: '大区切片器',
      selectionMode: 'exclude',
      columns: 2,
    });

    // 2. Create Date Timeline with QUARTER granularity
    await act(async () => {
      getReactProps(queryByTestId(container, 'yudao-inspector-timeline-granularity')!)?.onChange?.({
        target: { value: 'quarter' },
      });
      getReactProps(queryByTestId(container, 'yudao-inspector-timeline-title')!)?.onChange?.({
        target: { value: '季度时间轴' },
      });
    });
    await act(async () => {
      queryByTestId(container, 'yudao-inspector-create-timeline-btn')!.click();
    });
    expect(tpl.getTimelines(unitId)).toHaveLength(1);
    expect(tpl.getTimelines(unitId)[0]).toMatchObject({
      title: '季度时间轴',
      granularity: 'quarter',
    });

    // 3. Configure Pivot `Show Values As` (`percentOfGrandTotal` & `diffFromPrev` options available)
    const showAsSelect = queryByTestId(container, 'yudao-pivot-show-values-as')!;
    const optionValues = showAsSelect.options.map((o) => o.getAttribute('value'));
    expect(optionValues).toEqual([
      'normal',
      'percentOfGrandTotal',
      'percentOfRowTotal',
      'percentOfColumnTotal',
      'runningTotal',
      'rankAsc',
      'rankDesc',
      'diffFromPrev',
    ]);
    await act(async () => {
      getReactProps(showAsSelect)?.onChange?.({ target: { value: 'percentOfGrandTotal' } });
    });
    await act(async () => {
      queryByTestId(container, 'yudao-pivot-apply-btn')!.click();
    });
    expect(tpl.getPivots(unitId)[0]?.valueShowAs).toBe('percentOfGrandTotal');
    expect(tpl.getPivots(unitId)[0]?.valueFields?.[0]?.showValuesAs).toBe('percentOfGrandTotal');

    // Switch back to DataSheet and create a Standalone Chart Sheet with Log Axis + Multi-Level Category enabled
    await act(async () => {
      cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId,
        subUnitId: 's1',
      });
    });
    await act(async () => {
      getReactProps(queryByTestId(container, 'yudao-chart-log-scale-checkbox')!)?.onChange?.({
        target: { checked: true },
      });
      getReactProps(queryByTestId(container, 'yudao-chart-multilevel-checkbox')!)?.onChange?.({
        target: { checked: true },
      });
    });
    await act(async () => {
      queryByTestId(container, 'yudao-insert-chart-sheet-btn')!.click();
    });

    const csMeta = tpl.getTemplateMetadata(unitId).chartSheets ?? {};
    const csIds = Object.keys(csMeta);
    expect(csIds.length).toBe(1);
    const createdCsChart = tpl.getCharts(unitId).find((c) => c.sheetId === csIds[0]);
    expect(createdCsChart?.isChartSheet).toBe(true);
    expect(createdCsChart?.valueAxisScale).toBe('log');
    expect(createdCsChart?.multiLevelCategories).toBe(true);

    await act(async () => {
      root.unmount();
    });
    univer.dispose();
  });
});
