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
  enUS,
  ISheetsUIFeatureService,
  OpenSheetDataCleanOperation,
  SheetsUIFeatureService,
  zhCN,
} from '../index';
import { yudaoSheetsMenuSchema } from '../controllers/menu.schema';
import { mergeImportedTemplateMetadata } from '../operations/sheets-ui.operation';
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
    if (val) {
      this.appendChild(new MiniDomNode(this.ownerDocument, 3, '#text', String(val)));
    }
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

  insertBefore(child: MiniDomNode, ref: MiniDomNode | null): MiniDomNode {
    if (!ref) return this.appendChild(child);
    if (child.parentNode) child.parentNode.removeChild(child);
    const idx = this.childNodes.indexOf(ref);
    child.parentNode = this;
    if (idx >= 0) this.childNodes.splice(idx, 0, child);
    else this.childNodes.push(child);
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

  setAttribute(name: string, val: string): void {
    this.attributes.set(name, String(val));
    if (name === 'value') this.value = String(val);
    if (name === 'type') this.type = String(val);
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

  focus(): void {}

  addEventListener(): void {}
  removeEventListener(): void {}

  findByTestId(testId: string): MiniDomNode | null {
    if (this.attributes.get('data-testid') === testId) return this;
    for (const c of this.children) {
      const hit = c.findByTestId(testId);
      if (hit) return hit;
    }
    return null;
  }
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
  return key ? (node as any)[key] : undefined;
}

async function triggerReactClick(node: MiniDomNode): Promise<void> {
  const props = getReactProps(node);
  await act(async () => {
    props?.onClick?.({
      preventDefault: () => {},
      stopPropagation: () => {},
      currentTarget: node,
      target: node,
    });
  });
}

async function triggerReactChange(node: MiniDomNode, nextValue: string): Promise<void> {
  node.value = nextValue;
  const props = getReactProps(node);
  await act(async () => {
    props?.onChange?.({
      preventDefault: () => {},
      stopPropagation: () => {},
      currentTarget: node,
      target: { value: nextValue },
    });
  });
}

function createPreprocessTestWorkbook(): Partial<IWorkbookData> {
  return {
    id: 'wb-ui-16303',
    name: 'FilterView & Preprocess UI Workbook',
    sheetOrder: ['sheet-1'],
    sheets: {
      'sheet-1': {
        id: 'sheet-1',
        name: 'CleanSheet',
        rowCount: 20,
        columnCount: 10,
        cellData: {
          0: {
            0: { v: 'Dept', t: CellValueType.STRING },
            1: { v: 'Amount', t: CellValueType.STRING },
            2: { v: 'RawCsv', t: CellValueType.STRING },
          },
          1: {
            0: { v: '  Sales  ', t: CellValueType.STRING },
            1: { v: 300, t: CellValueType.NUMBER },
            2: { v: 'Alpha|100|OK', t: CellValueType.STRING },
          },
          2: {
            0: { v: 'R&D', t: CellValueType.STRING },
            1: { v: 120, t: CellValueType.NUMBER },
            2: { v: 'Beta|200|HOLD', t: CellValueType.STRING },
          },
          3: {
            0: { v: 'Sales', t: CellValueType.STRING },
            1: { v: 500, t: CellValueType.NUMBER },
            2: { v: 'Gamma|300|OK', t: CellValueType.STRING },
          },
          4: {
            0: { v: 'R&D', t: CellValueType.STRING },
            1: { v: 120, t: CellValueType.NUMBER },
            2: { v: 'Beta|200|HOLD', t: CellValueType.STRING },
          },
        },
      },
    },
  };
}

describe('v1.6.303 Sheets-UI Independent Filter Views & Data Preprocess Workbench Controls', () => {
  const prevGlobals: Record<string, any> = {};

  beforeEach(() => {
    for (const k of ['window', 'document', 'navigator', 'HTMLElement', 'IS_REACT_ACT_ENVIRONMENT']) {
      prevGlobals[k] = (globalThis as any)[k];
    }
    const doc = new MiniDomDocument();
    const win: any = {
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
      setTimeout,
      clearTimeout,
    };
    doc.defaultView = win;
    (globalThis as any).document = doc;
    (globalThis as any).window = win;
    (globalThis as any).HTMLElement = MiniDomNode;
    (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
    Object.defineProperty(globalThis, 'navigator', {
      value: win.navigator,
      configurable: true,
      writable: true,
    });
  });

  afterEach(() => {
    for (const k of ['window', 'document', 'HTMLElement', 'IS_REACT_ACT_ENVIRONMENT']) {
      const v = prevGlobals[k];
      if (v === undefined) delete (globalThis as any)[k];
      else (globalThis as any)[k] = v;
    }
    Object.defineProperty(globalThis, 'navigator', {
      value: prevGlobals.navigator,
      configurable: true,
      writable: true,
    });
  });

  function mountInspector() {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    const injector = univer.__getInjector();
    injector.get(LocaleService).load({
      [LocaleType.ZH_CN]: zhCN,
      [LocaleType.EN_US]: enUS,
    });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    injector.add([
      ISheetsUIFeatureService,
      { useFactory: () => new SheetsUIFeatureService({ datasetBinding: true, printTemplate: true }) },
    ]);
    if (!injector.has(IRenderManagerService)) {
      injector.add([
        IRenderManagerService,
        {
          useValue: {
            created$: { subscribe: () => ({ unsubscribe: () => {} }) },
            getRenderById: () => null,
          } as any,
        },
      ]);
    }
    const wb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      createPreprocessTestWorkbook()
    );
    const ConnectedInspector = connectInjector(SheetInspectorPanel, injector);
    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const root = createRoot(container as unknown as Element);
    return {
      univer,
      injector,
      wb,
      container,
      root,
      ConnectedInspector,
      tplSvc: injector.get(ISheetTemplateService),
      cmdSvc: injector.get(ICommandService),
      selSvc: injector.get(SheetsSelectionsService),
    };
  }

  it('1. creates, renames, filters/sorts, switches, exits, and deletes Independent Filter Views in SheetInspectorPanel', async () => {
    const ctx = mountInspector();
    try {
      await act(async () => {
        ctx.root.render(React.createElement(ctx.ConnectedInspector));
      });

      const fvCard = ctx.container.findByTestId('yudao-filter-view-card');
      expect(fvCard).not.toBeNull();
      expect(fvCard!.textContent).toContain('独立筛选视图');

      // Create filter view from A1:C5
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-name-input')!, '销售高额视图');
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-range-input')!, 'A1:C5');
      await triggerReactClick(ctx.container.findByTestId('yudao-fv-create-btn')!);

      const sheetId = ctx.wb.getActiveSheet()!.getSheetId();
      let views = ctx.tplSvc.getTemplateMetadata(ctx.wb.getUnitId()).filterViews ?? [];
      expect(views).toHaveLength(1);
      expect(views[0].name).toBe('销售高额视图');
      expect(views[0].range).toBe('A1:C5');
      expect(
        ctx.tplSvc.getTemplateMetadata(ctx.wb.getUnitId()).activeFilterViewBySheet?.[sheetId]
      ).toBe(views[0].id);

      // Rename the active filter view
      await triggerReactChange(
        ctx.container.findByTestId('yudao-fv-rename-input')!,
        '销售精筛视图'
      );
      await triggerReactClick(ctx.container.findByTestId('yudao-fv-rename-btn')!);
      views = ctx.tplSvc.getTemplateMetadata(ctx.wb.getUnitId()).filterViews ?? [];
      expect(views[0].name).toBe('销售精筛视图');

      // Apply column B (colIndex 1) > 200 filter + descending sort
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-col-select')!, '1');
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-op-select')!, '>');
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-val-input')!, '200');
      await triggerReactChange(ctx.container.findByTestId('yudao-fv-sort-select')!, 'desc');
      await triggerReactClick(ctx.container.findByTestId('yudao-fv-apply-rule-btn')!);

      const sheetCfg = ctx.wb.getActiveSheet()!.getConfig();
      // Row 2 (Amount=120) and Row 4 (Amount=120) should be hidden (hd === 1), while Row 1 (300) and Row 3 (500) stay visible!
      expect(sheetCfg.rowData?.[2]?.hd).toBe(1);
      expect(sheetCfg.rowData?.[4]?.hd).toBe(1);
      expect(sheetCfg.rowData?.[1]?.hd ?? 0).toBe(0);
      expect(sheetCfg.rowData?.[3]?.hd ?? 0).toBe(0);

      // Exit to default view restores hidden rows
      await triggerReactClick(ctx.container.findByTestId('yudao-fv-exit-btn')!);
      expect(
        ctx.tplSvc.getTemplateMetadata(ctx.wb.getUnitId()).activeFilterViewBySheet?.[sheetId]
      ).toBeNull();
      expect(ctx.wb.getActiveSheet()!.getConfig().rowData?.[2]?.hd ?? 0).toBe(0);

      // Delete filter view
      await triggerReactClick(ctx.container.findByTestId('yudao-fv-delete-btn')!);
      expect(ctx.tplSvc.getTemplateMetadata(ctx.wb.getUnitId()).filterViews ?? []).toHaveLength(0);
    } finally {
      await act(async () => {
        ctx.root.unmount();
      });
      ctx.univer.dispose();
    }
  });

  it('2. executes Trim Whitespace, Deduplicate Rows, and Text to Columns from SheetInspectorPanel and registers ribbon schema cleanly', async () => {
    // Verify menu schema & mergeImportedTemplateMetadata filterView isolation
    expect(OpenSheetDataCleanOperation.id).toBe('yudao-sheets-ui.operation.open-data-clean');
    expect(JSON.stringify(yudaoSheetsMenuSchema)).toContain('yudao-sheets-ui.menu.data-clean');
    const merged = mergeImportedTemplateMetadata(
      {
        datasets: [],
        filterViews: [{ id: 'stale', name: 'Stale', sheetId: 's1', range: 'A1:B2', criteriaByCol: {} }],
        activeFilterViewBySheet: { s1: 'stale' },
      },
      {}
    );
    expect(merged.filterViews).toBeUndefined();
    expect(merged.activeFilterViewBySheet).toBeUndefined();

    const ctx = mountInspector();
    try {
      await act(async () => {
        ctx.root.render(React.createElement(ctx.ConnectedInspector));
      });

      const prepCard = ctx.container.findByTestId('yudao-preprocess-card');
      expect(prepCard).not.toBeNull();
      expect(prepCard!.textContent).toContain('数据清洗与分列');

      // 1) Trim whitespace on A1:C5 -> '  Sales  ' at A2 becomes 'Sales'
      await triggerReactChange(
        ctx.container.findByTestId('yudao-preprocess-range-input')!,
        'A1:C5'
      );
      await triggerReactClick(ctx.container.findByTestId('yudao-preprocess-trim-btn')!);
      expect(ctx.wb.getActiveSheet()!.getCellRaw(1, 0)?.v).toBe('Sales');

      // 2) Deduplicate rows on A1:C5 -> duplicate row 4 ('R&D', 120, 'Beta|200|HOLD') is removed!
      await triggerReactClick(ctx.container.findByTestId('yudao-preprocess-dedup-btn')!);
      expect(ctx.wb.getActiveSheet()!.getCellRaw(4, 0)?.v ?? null).toBeNull();
      expect(ctx.wb.getActiveSheet()!.getCellRaw(2, 0)?.v).toBe('R&D');

      // 3) Split Text to Columns on C2:C4 using pipe '|' delimiter -> writes into C, D, E!
      await triggerReactChange(
        ctx.container.findByTestId('yudao-preprocess-range-input')!,
        'C2:C4'
      );
      await triggerReactChange(
        ctx.container.findByTestId('yudao-preprocess-delimiter-select')!,
        'pipe'
      );
      await triggerReactClick(ctx.container.findByTestId('yudao-preprocess-split-btn')!);

      const sheet = ctx.wb.getActiveSheet()!;
      expect(sheet.getCellRaw(1, 2)?.v).toBe('Alpha');
      expect(Number(sheet.getCellRaw(1, 3)?.v)).toBe(100);
      expect(sheet.getCellRaw(1, 4)?.v).toBe('OK');
      expect(sheet.getCellRaw(2, 2)?.v).toBe('Beta');
      expect(Number(sheet.getCellRaw(2, 3)?.v)).toBe(200);
      expect(sheet.getCellRaw(2, 4)?.v).toBe('HOLD');
    } finally {
      await act(async () => {
        ctx.root.unmount();
      });
      ctx.univer.dispose();
    }
  });
});
