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
import {
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
  UniverSheetsPlugin,
} from '@univerjs/sheets';
import { connectInjector } from '@univerjs/ui';
import {
  ISheetTemplateService,
  UniverSheetsExtPlugin,
} from '@yudaocode/univer-sheets';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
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

  click(): void {
    const props = getReactProps(this);
    props?.onClick?.({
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

describe('v1.6.218 Sheets UI Pro Inspector & Overlay Capabilities', () => {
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

  it('drives Chart Configurator, 4-Quadrant Pivot Panel, Step Formula Evaluator, and Watch Window in SheetInspectorPanel', async () => {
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
        id: 'wb-ui-pro',
        name: 'UI Pro Workbook',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Sheet1',
            rowCount: 20,
            columnCount: 10,
            cellData: {
              0: {
                0: { f: '=ROUND((B1+C1)*1.2, 1)', v: 360, t: CellValueType.NUMBER },
                1: { v: 100, t: CellValueType.NUMBER },
                2: { v: 200, t: CellValueType.NUMBER },
                5: { v: '金额', t: CellValueType.STRING },
              },
              1: {
                0: { v: '华东', t: CellValueType.STRING },
                1: { v: '软件', t: CellValueType.STRING },
                5: { v: 500, t: CellValueType.NUMBER },
              },
              2: {
                0: { v: '华南', t: CellValueType.STRING },
                1: { v: '云服务', t: CellValueType.STRING },
                5: { v: 800, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
      }
    );

    const tpl = injector.get(ISheetTemplateService);
    const unitId = workbook.getUnitId();
    tpl.addOrUpdateChart(unitId, {
      id: 'c-init',
      sheetId: 's1',
      title: '初始图表',
      chartType: 'column',
      categoryRange: 'A2:A3',
      valueRange: 'F2:F3',
      left: 400,
      top: 40,
      width: 280,
      height: 180,
    });

    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const ConnectedInspector = connectInjector(SheetInspectorPanel, injector);
    const root = createRoot(container as unknown as Element);

    await act(async () => {
      root.render(React.createElement(ConnectedInspector));
    });

    // Switch to analytics tab
    const analyticsTabBtn =
      findButtonsByText(container, zhCN.yudaoSheets.inspector.subTabAnalytics)[0] ??
      findButtonsByText(container, 'yudaoSheets.inspector.subTabAnalytics')[0];
    expect(analyticsTabBtn).toBeDefined();
    await act(async () => {
      analyticsTabBtn.click();
    });

    // 1. Chart Configurator edits existing chart via UpdateSheetChartCommand
    const chartInspector = queryByTestId(container, 'yudao-chart-inspector');
    expect(chartInspector).not.toBeNull();

    const typeSelect = queryByTestId(container, 'yudao-chart-inspector-type')!;
    await act(async () => {
      getReactProps(typeSelect)?.onChange?.({ target: { value: 'combo' } });
    });
    expect(tpl.getCharts(unitId)[0].chartType).toBe('combo');
    expect(tpl.getCharts(unitId)[0].secondarySeriesIndices).toEqual([1]);

    const trendSelect = queryByTestId(container, 'yudao-chart-inspector-trendline')!;
    await act(async () => {
      getReactProps(trendSelect)?.onChange?.({ target: { value: 'polynomial' } });
    });
    const updatedTrend = tpl.getCharts(unitId)[0].trendline;
    expect(typeof updatedTrend === 'object' ? updatedTrend.type : '').toBe('polynomial');

    const errSelect = queryByTestId(container, 'yudao-chart-inspector-errbars')!;
    await act(async () => {
      getReactProps(errSelect)?.onChange?.({ target: { value: 'percentage' } });
    });
    const updatedErr = tpl.getCharts(unitId)[0].errorBars;
    expect(updatedErr && !Array.isArray(updatedErr) ? updatedErr.type : '').toBe('percentage');

    // 2. 4-Quadrant Pivot Configurator generates PivotTable
    expect(queryByTestId(container, 'yudao-pivot-quadrants')).not.toBeNull();
    const pivotApplyBtn = queryByTestId(container, 'yudao-pivot-apply-btn')!;
    await act(async () => {
      pivotApplyBtn.click();
    });
    expect(tpl.getPivots(unitId).length).toBeGreaterThanOrEqual(1);

    // 3. Step-by-Step Formula Evaluator & Watch Window (switch active sheet back to s1 after pivot creation)
    const cmdService = injector.get(ICommandService);
    await act(async () => {
      cmdService.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId: 'wb-ui-pro',
        subUnitId: 's1',
      });
    });
    const selService = injector.get(SheetsSelectionsService);
    await act(async () => {
      selService.addSelections('wb-ui-pro', 's1', [
        {
          range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
          primary: {
            startRow: 0,
            endRow: 0,
            startColumn: 0,
            endColumn: 0,
            actualRow: 0,
            actualColumn: 0,
            isMerged: false,
            isMergedMainCell: false,
          },
          style: null,
        },
      ]);
    });

    const stepIntoBtn = queryByTestId(container, 'yudao-formula-step-into')!;
    const evalNextBtn = queryByTestId(container, 'yudao-formula-eval-next')!;
    await act(async () => {
      stepIntoBtn.click();
    });
    expect(queryByTestId(container, 'yudao-formula-current-step')?.textContent).toContain('ROUND');
    await act(async () => {
      evalNextBtn.click();
    });
    expect(queryByTestId(container, 'yudao-formula-current-step')?.textContent).toBeTruthy();

    // Add cross-sheet style watch reference `Sheet1!C1`
    const watchInput = queryByTestId(container, 'yudao-watch-ref-input')!;
    const watchAddBtn = queryByTestId(container, 'yudao-watch-add-input-btn')!;
    await act(async () => {
      getReactProps(watchInput)?.onChange?.({ target: { value: 'Sheet1!C1' } });
    });
    await act(async () => {
      watchAddBtn.click();
    });
    expect(tpl.getTemplateMetadata(unitId).watchCells?.some((w) => w.cellRef === 'C1')).toBe(true);

    // 4. Verify SheetRichOverlayHost mounts cleanly without errors
    const overlayContainer = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(overlayContainer);
    void injector.get(ICommandService);
    void injector.get(IRenderManagerService);
    const ConnectedOverlay = connectInjector(SheetRichOverlayHost, injector);
    const overlayRoot = createRoot(overlayContainer as unknown as Element);
    await act(async () => {
      overlayRoot.render(React.createElement(ConnectedOverlay));
    });

    await act(async () => {
      overlayRoot.unmount();
      root.unmount();
    });
    univer.dispose();
  });
});
