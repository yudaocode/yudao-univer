import {
  CellValueType,
  type IWorkbookData,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { IRenderManagerService, UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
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

describe('v1.6.304 SheetRichOverlayHost PivotChart Visual Controls (Field Badges & +/- Expand/Collapse)', () => {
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

  it('renders PivotChart field badges & +/- expand/collapse buttons when enabled, collapses/expands hierarchy interactively, and hides controls when disabled', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN, locales: { [LocaleType.ZH_CN]: zhCN } });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);

    const injector = univer.__getInjector();
    injector.get(LocaleService).load({ [LocaleType.ZH_CN]: zhCN });
    const featureSvc = new SheetsUIFeatureService({
      datasetBinding: true,
      printTemplate: true,
      visualTab: true,
      analyticsTab: true,
    });
    injector.add([ISheetsUIFeatureService, { useValue: featureSvc }]);

    const wbData: Partial<IWorkbookData> = {
      id: 'wb-ui-pc-16304',
      name: 'PivotChart Controls UI',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sales',
          rowCount: 30,
          columnCount: 10,
          cellData: {
            0: {
              0: { v: 'Region', t: CellValueType.STRING },
              1: { v: 'City', t: CellValueType.STRING },
              2: { v: 'Revenue', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 'Shanghai', t: CellValueType.STRING },
              2: { v: 120, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 'Suzhou', t: CellValueType.STRING },
              2: { v: 180, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 'West', t: CellValueType.STRING },
              1: { v: 'Chengdu', t: CellValueType.STRING },
              2: { v: 250, t: CellValueType.NUMBER },
            },
          },
        },
      },
    };

    univer.createUnit(UniverInstanceType.UNIVER_SHEET, wbData);
    installMockCanvasRenderUnit(univer, 'wb-ui-pc-16304');

    const tplSvc = injector.get(ISheetTemplateService);
    tplSvc.setTemplateMetadata('wb-ui-pc-16304', {
      pivots: [
        {
          id: 'piv_ui_1',
          sourceSheetId: 's1',
          targetSheetId: 's1',
          sourceRange: 'A1:C4',
          rowFields: ['src_field_0', 'src_field_1'],
          valueFields: [{ field: 'src_field_2', colIndex: 2, aggFunc: 'SUM' }],
        },
      ],
      charts: [
        {
          id: 'pc_ui_1',
          sheetId: 's1',
          sourceSheetId: 's1',
          pivotId: 'piv_ui_1',
          title: 'Regional Sales PivotChart',
          chartType: 'column',
          categoryRange: 'A2:A4',
          valueRange: 'C2:C4',
          left: 320,
          top: 30,
          width: 460,
          height: 280,
          proSpec: {
            pivotTableId: 'piv_ui_1',
            controls: {
              fieldButtonsVisible: true,
              expandCollapseButtonsVisible: true,
            },
            pivotResolvedData: {
              categories: ['East / Shanghai', 'East / Suzhou', 'West / Chengdu'],
              series: [{ name: 'Revenue', values: [120, 180, 250] }],
            },
          },
        },
      ],
    });

    const ConnectedOverlay = connectInjector(SheetRichOverlayHost, injector);
    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const root = createRoot(container as unknown as Element);

    await act(async () => {
      root.render(React.createElement(ConnectedOverlay));
    });

    // Both field badges and +/- expand/collapse buttons are visible
    const badgesNode = queryByTestId(container, 'yudao-pivot-chart-field-badges');
    const expandCollapseNode = queryByTestId(container, 'yudao-pivot-chart-expand-collapse');
    const expandBtn = queryByTestId(container, 'yudao-pivot-chart-expand-btn');
    const collapseBtn = queryByTestId(container, 'yudao-pivot-chart-collapse-btn');
    expect(badgesNode).not.toBeNull();
    expect(badgesNode!.textContent).toContain('Region');
    expect(badgesNode!.textContent).toContain('City');
    expect(badgesNode!.textContent).toContain('Revenue');
    expect(expandCollapseNode).not.toBeNull();
    expect(expandBtn?.textContent).toBe('+');
    expect(collapseBtn?.textContent).toBe('-');

    // Click '-' collapse button -> collapses categories from ['East / Shanghai', ...] to ['East', 'West']
    await act(async () => {
      collapseBtn!.click();
    });
    const collapsedChart = tplSvc.getCharts('wb-ui-pc-16304')[0];
    expect((collapsedChart.proSpec as any)?.pivotResolvedData?.categories).toEqual([
      'East',
      'West',
    ]);
    expect((collapsedChart.proSpec as any)?.pivotResolvedData?.series?.[0]?.values).toEqual([
      300,
      250,
    ]);

    // Click '+' expand button -> expands categories back to ['East / Shanghai', 'East / Suzhou', 'West / Chengdu']
    await act(async () => {
      expandBtn!.click();
    });
    const expandedChart = tplSvc.getCharts('wb-ui-pc-16304')[0];
    expect((expandedChart.proSpec as any)?.pivotResolvedData?.categories).toEqual([
      'East / Shanghai',
      'East / Suzhou',
      'West / Chengdu',
    ]);

    // Hide fieldButtonsVisible while keeping expandCollapseButtonsVisible
    await act(async () => {
      tplSvc.addOrUpdateChart('wb-ui-pc-16304', {
        ...expandedChart,
        proSpec: {
          ...(expandedChart.proSpec as any),
          controls: {
            fieldButtonsVisible: false,
            expandCollapseButtonsVisible: true,
          },
        },
      });
    });
    expect(queryByTestId(container, 'yudao-pivot-chart-field-badges')).toBeNull();
    expect(queryByTestId(container, 'yudao-pivot-chart-expand-collapse')).not.toBeNull();

    // Hide expandCollapseButtonsVisible too -> entire controls bar disappears
    await act(async () => {
      tplSvc.addOrUpdateChart('wb-ui-pc-16304', {
        ...expandedChart,
        proSpec: {
          ...(expandedChart.proSpec as any),
          controls: {
            fieldButtonsVisible: false,
            expandCollapseButtonsVisible: false,
          },
        },
      });
    });
    expect(queryByTestId(container, 'yudao-pivot-chart-controls-bar')).toBeNull();

    await act(async () => {
      root.unmount();
    });
    univer.dispose();
  });
});
