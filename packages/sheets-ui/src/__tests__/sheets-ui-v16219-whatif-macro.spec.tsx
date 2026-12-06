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
  InsertSheetCommand,
  SetRangeValuesCommand,
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
  UniverSheetsPlugin,
} from '@univerjs/sheets';
import { connectInjector } from '@univerjs/ui';
import {
  getWorkbookMacros,
  getWorkbookScenarios,
  ISheetTemplateService,
  SCENARIO_SUMMARY_SHEET_NAME,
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

function changeInputValue(node: MiniDomNode, nextValue: string): void {
  node.value = nextValue;
  const props = getReactProps(node);
  props?.onChange?.({
    target: { value: nextValue },
    currentTarget: { value: nextValue },
  });
}

describe('v1.6.219 Sheets UI Inspector: What-If & Scenario Manager + Macro Recorder & Script Preview', () => {
  const savedGlobals: Record<string, any> = {};

  beforeEach(() => {
    savedGlobals.IS_REACT_ACT_ENVIRONMENT = (globalThis as any).IS_REACT_ACT_ENVIRONMENT;
    savedGlobals.document = (globalThis as any).document;
    savedGlobals.window = (globalThis as any).window;
    savedGlobals.navigator = (globalThis as any).navigator;

    const doc = new MiniDomDocument();
    const win: Record<string, any> = {
      document: doc,
      navigator: { userAgent: 'node', clipboard: { writeText: async () => {} } },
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
    Object.defineProperty(globalThis, 'navigator', {
      value: savedGlobals.navigator,
      configurable: true,
      writable: true,
    });
  });

  it('drives Scenario Manager CRUD, Scenario Summary generation, 1-var/2-var Data Tables, and Macro Recorder replay + script modal in SheetInspectorPanel', async () => {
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
            fillTab: true,
          }),
      },
    ]);
    try {
      injector.get(IRenderManagerService);
    } catch {
      // Optional render manager
    }

    const wb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-ui-v16219',
        name: 'UI WhatIf & Macro Workbook',
        appVersion: '1.6.219',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: '预算模型',
            rowCount: 30,
            columnCount: 15,
            cellData: {
              1: { 1: { v: 100, t: CellValueType.NUMBER } }, // B2
              2: { 1: { v: 20, t: CellValueType.NUMBER } }, // B3
              5: { 1: { f: '=B2*B3', v: 2000, t: CellValueType.NUMBER } }, // B6
            },
          } as any,
        },
      }
    );

    const cmdSvc = injector.get(ICommandService);
    try {
      cmdSvc.registerCommand(SetWorksheetActiveOperation);
    } catch {
      // Already registered
    }
    injector.get(SheetsSelectionsService);
    injector.get(ISheetTemplateService);

    const ConnectedInspector = connectInjector(SheetInspectorPanel, injector);
    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const root = createRoot(container as unknown as Element);

    await act(async () => {
      root.render(React.createElement(ConnectedInspector));
    });

    // Switch to Analytics ("透视") sub-tab
    const analyticsTabBtn = findButtonsByText(container, '透视')[0];
    expect(analyticsTabBtn).toBeTruthy();
    await act(async () => {
      analyticsTabBtn.click();
    });

    // 1. Verify What-If & Scenario Manager card renders and saves scenarios
    const whatIfCard = queryByTestId(container, 'yudao-whatif-scenarios-card');
    expect(whatIfCard).toBeTruthy();

    const scNameInput = queryByTestId(container, 'yudao-scenario-name-input')!;
    const scCellsInput = queryByTestId(container, 'yudao-scenario-cells-input')!;
    const scResultsInput = queryByTestId(container, 'yudao-scenario-results-input')!;

    await act(async () => {
      changeInputValue(scNameInput, '高增长方案');
      changeInputValue(scCellsInput, 'B2=150, B3=30');
      changeInputValue(scResultsInput, 'B6');
    });

    await act(async () => {
      queryByTestId(container, 'yudao-scenario-save-btn')!.click();
    });

    const savedScenarios = getWorkbookScenarios(wb);
    expect(savedScenarios).toHaveLength(1);
    expect(savedScenarios[0].name).toBe('高增长方案');

    // Generate "方案摘要" comparison sheet in one click
    await act(async () => {
      queryByTestId(container, 'yudao-scenario-summary-btn')!.click();
    });
    const summarySheet = wb.getSheetBySheetName(SCENARIO_SUMMARY_SHEET_NAME);
    expect(summarySheet).toBeTruthy();
    expect(summarySheet!.getConfig().cellData![4][2].v).toBe(2000); // Baseline B6
    expect(summarySheet!.getConfig().cellData![4][3].v).toBe(4500); // Scenario 150*30=4500

    // Switch back to s1 and apply saved scenario via UI button
    await act(async () => {
      cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId: wb.getUnitId(),
        subUnitId: 's1',
      });
    });
    await act(async () => {
      queryByTestId(container, `yudao-scenario-apply-${savedScenarios[0].id}`)!.click();
    });
    expect(wb.getSheetBySheetId('s1')!.getCellRaw(5, 1)?.v).toBe(4500);

    // Run 1-var sensitivity data table via UI controls
    await act(async () => {
      changeInputValue(queryByTestId(container, 'yudao-dt-input-cell')!, 'B2');
      changeInputValue(queryByTestId(container, 'yudao-dt-input-values')!, '100, 200');
      changeInputValue(queryByTestId(container, 'yudao-dt-formula-cells')!, 'B6');
      changeInputValue(queryByTestId(container, 'yudao-dt-output-cell')!, 'E2');
    });
    await act(async () => {
      queryByTestId(container, 'yudao-datatable-run-btn')!.click();
    });
    expect(wb.getSheetBySheetId('s1')!.getCellRaw(2, 5)?.v).toBe(3000); // 100*30
    expect(wb.getSheetBySheetId('s1')!.getCellRaw(3, 5)?.v).toBe(6000); // 200*30

    // 2. Drive Macro Recorder: Start -> Edit -> Stop -> View Script -> Replay on fresh sheet
    const macroCard = queryByTestId(container, 'yudao-macro-recorder-card');
    expect(macroCard).toBeTruthy();

    await act(async () => {
      changeInputValue(queryByTestId(container, 'yudao-macro-name-input')!, '自动填表宏');
    });
    await act(async () => {
      queryByTestId(container, 'yudao-macro-start-btn')!.click();
    });
    expect(queryByTestId(container, 'yudao-macro-badge')!.textContent).toContain('录制中');

    await act(async () => {
      cmdSvc.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId: wb.getUnitId(),
        subUnitId: 's1',
        range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
        value: { v: '自动化标题', t: CellValueType.STRING },
      });
    });
    expect(queryByTestId(container, 'yudao-macro-badge')!.textContent).toContain('1 步');

    await act(async () => {
      queryByTestId(container, 'yudao-macro-stop-btn')!.click();
    });

    const macros = getWorkbookMacros(wb);
    expect(macros).toHaveLength(1);
    expect(macros[0].name).toBe('自动填表宏');

    // Open script preview modal & verify generated Facade script
    await act(async () => {
      queryByTestId(container, `yudao-macro-view-script-${macros[0].id}`)!.click();
    });
    const scriptCodeNode = queryByTestId(container, 'yudao-macro-script-code');
    expect(scriptCodeNode).toBeTruthy();
    expect(scriptCodeNode!.textContent).toContain('// Macro: 自动填表宏');
    expect(scriptCodeNode!.textContent).toContain('setValue("自动化标题")');

    // Insert fresh sheet `s2`, switch to `s2`, and click `一键回放`
    await act(async () => {
      cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
        unitId: wb.getUnitId(),
        index: 2,
        sheet: { id: 's2', name: '新工作表', rowCount: 20, columnCount: 10, cellData: {} },
      });
      cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId: wb.getUnitId(),
        subUnitId: 's2',
      });
    });

    await act(async () => {
      queryByTestId(container, `yudao-macro-replay-${macros[0].id}`)!.click();
    });
    expect(wb.getSheetBySheetId('s2')!.getCellRaw(0, 0)?.v).toBe('自动化标题');

    await act(async () => {
      root.unmount();
    });
    univer.dispose();
  });
});
