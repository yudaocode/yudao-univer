import {
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleType,
  Univer,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { connectInjector } from '@univerjs/ui';
import {
  exportXlsxBytes,
  ISheetIoService,
  UniverSheetsExtPlugin,
} from '@yudaocode/univer-sheets';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  ImportSheetFileOperation,
  ISheetsUIFeatureService,
  OpenSheetModalOperation,
  SheetPreviewAndIoModal,
  SheetsUIFeatureService,
} from '../index';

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
  multiple = false;
  disabled = false;
  type = '';
  accept = '';
  download = '';
  href = '';
  srcDoc = '';
  title = '';
  private _listeners = new Map<string, Set<(...args: any[]) => void>>();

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
      this.appendChild(this.ownerDocument.createTextNode(String(val)));
    }
  }

  set nodeValue(val: string | null) {
    this.textValue = val ?? '';
  }

  get nodeValue(): string | null {
    return this.nodeType === 3 ? this.textValue : null;
  }

  appendChild(child: MiniDomNode): MiniDomNode {
    if (child.parentNode) {
      child.parentNode.removeChild(child);
    }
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
    if (newNode.parentNode) {
      newNode.parentNode.removeChild(newNode);
    }
    const idx = this.childNodes.indexOf(refNode);
    newNode.parentNode = this;
    if (idx >= 0) {
      this.childNodes.splice(idx, 0, newNode);
    } else {
      this.childNodes.push(newNode);
    }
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

  addEventListener(type: string, fn: (...args: any[]) => void): void {
    if (!this._listeners.has(type)) {
      this._listeners.set(type, new Set());
    }
    this._listeners.get(type)!.add(fn);
  }

  removeEventListener(type: string, fn: (...args: any[]) => void): void {
    this._listeners.get(type)?.delete(fn);
  }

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

function createSampleXlsxBytes(sheetName: string, cellValue: string): Uint8Array {
  return exportXlsxBytes({
    id: 'wb-sample',
    name: 'Sample Import',
    appVersion: '1.6.210',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: sheetName,
        cellData: {
          0: { 0: { v: cellValue, t: CellValueType.STRING } },
        },
      } as any,
    },
  });
}

describe('Unified SheetPreviewAndIoModal & ImportSheetFileOperation UX', () => {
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

  function setupTestWorkbench(defaultIoTarget?: 'auto' | 'browser' | 'server') {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin, {
      defaultIoTarget,
    });

    const injector = univer.__getInjector();
    injector.add([
      ISheetsUIFeatureService,
      { useFactory: () => new SheetsUIFeatureService({ datasetBinding: true, printTemplate: true }) },
    ]);

    const cmdService = injector.get(ICommandService);
    cmdService.registerCommand(OpenSheetModalOperation);
    cmdService.registerCommand(ImportSheetFileOperation);

    const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-designer',
        name: 'Designer Active Workbook',
        sheetOrder: ['orig-1'],
        sheets: {
          'orig-1': {
            id: 'orig-1',
            name: '设计原表',
            cellData: {
              0: { 0: { v: 'ORIGINAL_DESIGNER_CELL', t: CellValueType.STRING } },
            },
          } as any,
        },
      }
    );

    const container = (globalThis as any).document.createElement('div') as MiniDomNode;
    (globalThis as any).document.body.appendChild(container);
    const ConnectedModal = connectInjector(SheetPreviewAndIoModal, injector);
    const root = createRoot(container as unknown as Element);

    return {
      univer,
      injector,
      workbook,
      cmdService,
      ioService: injector.get(ISheetIoService),
      featureService: injector.get(ISheetsUIFeatureService),
      container,
      root,
      ConnectedModal,
    };
  }

  it('1. opens modal on import tab when ImportSheetFileOperation is triggered without params.file, while supporting programmatic { file } import', async () => {
    const ctx = setupTestWorkbench();
    await act(async () => {
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    expect(ctx.featureService.isModalOpen()).toBe(false);
    expect(queryByTestId(ctx.container, 'yudao-io-modal')).toBeNull();

    // Interactive Ribbon click (no params.file) opens unified modal on 'import' tab
    await act(async () => {
      ctx.cmdService.syncExecuteCommand(ImportSheetFileOperation.id);
    });

    expect(ctx.featureService.isModalOpen()).toBe(true);
    expect(ctx.featureService.getModalTab()).toBe('import');
    expect(queryByTestId(ctx.container, 'yudao-io-modal')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pick-file')?.textContent).toBe('选择文件导入');
    // Workbook was NOT touched
    expect(ctx.workbook.save().sheets['orig-1'].cellData?.[0]?.[0]?.v).toBe('ORIGINAL_DESIGNER_CELL');

    // Programmatic execution with explicit `params.file` still imports directly
    const directBytes = createSampleXlsxBytes('编程直导页', 'DIRECT_FILE_IMPORTED');
    const directFile = new File([directBytes as BlobPart], 'programmatic.xlsx');
    await act(async () => {
      await ctx.cmdService.executeCommand(ImportSheetFileOperation.id, { file: directFile });
    });
    expect(ctx.workbook.save().sheets['sheet-1'].cellData?.[0]?.[0]?.v).toBe('DIRECT_FILE_IMPORTED');

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });

  it('2. stages import into pendingImport (cancel vs confirm without calling onSave) and displays per-format target availability badges', async () => {
    const ctx = setupTestWorkbench();
    const onSaveSpy = vi.fn();

    // Initially no server import/export hooks -> browser='可用', server='未接入'
    ctx.ioService.setAdapter({
      name: 'host-save-only',
      onSave: onSaveSpy,
    });

    await act(async () => {
      ctx.featureService.openModal('import');
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    const browserBtn = queryByTestId(ctx.container, 'yudao-io-target-browser')!;
    const serverBtn = queryByTestId(ctx.container, 'yudao-io-target-server')!;
    expect(browserBtn.textContent).toContain('浏览器处理');
    expect(browserBtn.textContent).toContain('可用');
    expect(serverBtn.textContent).toContain('服务端处理');
    expect(serverBtn.textContent).toContain('未接入');

    // Register server adapter supporting only xlsx export (not csv) to verify '不支持当前格式'
    await act(async () => {
      ctx.ioService.setAdapter({
        name: 'selective-server',
        onSave: onSaveSpy,
        exportSheet: async () => new Uint8Array([1, 2, 3]),
        serverFormats: { export: ['xlsx'] },
      });
    });

    await act(async () => {
      ctx.featureService.setModalTab('export');
    });
    expect(queryByTestId(ctx.container, 'yudao-io-target-server')?.textContent).toContain('可用');

    const fmtSelect = queryByTestId(ctx.container, 'yudao-io-export-format')!;
    await act(async () => {
      getReactProps(fmtSelect)?.onChange?.({ target: { value: 'csv' } });
    });
    expect(queryByTestId(ctx.container, 'yudao-io-target-server')?.textContent).toContain(
      '不支持当前格式'
    );

    // Switch back to import tab and stage a file
    await act(async () => {
      ctx.featureService.setModalTab('import');
    });

    const stagedBytes = createSampleXlsxBytes('预算暂存表', 'STAGED_BUDGET_2026');
    const stagedFile = new File([stagedBytes as BlobPart], 'budget-2026.xlsx');
    const fileInput = queryByTestId(ctx.container, 'yudao-io-file-input')!;

    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [stagedFile], value: 'budget-2026.xlsx' },
      });
    });

    // Pending staged result appears; live workbook is STILL untouched!
    const stagedCard = queryByTestId(ctx.container, 'yudao-io-staged-result');
    expect(stagedCard).not.toBeNull();
    expect(stagedCard!.textContent).toContain('budget-2026.xlsx');
    expect(stagedCard!.textContent).toContain('浏览器处理');
    expect(stagedCard!.textContent).toContain('共 1 个工作表');
    expect(stagedCard!.textContent).toContain('预算暂存表');
    expect(queryByTestId(ctx.container, 'yudao-io-warnings')?.textContent).toBe('无兼容性警告');
    expect(ctx.workbook.save().sheets['orig-1']?.cellData?.[0]?.[0]?.v).toBe(
      'ORIGINAL_DESIGNER_CELL'
    );

    // Clicking Cancel clears pendingImport without touching live workbook
    await act(async () => {
      queryByTestId(ctx.container, 'yudao-io-cancel-import')!.click();
    });
    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')).toBeNull();
    expect(ctx.workbook.save().sheets['orig-1']?.cellData?.[0]?.[0]?.v).toBe(
      'ORIGINAL_DESIGNER_CELL'
    );

    // Pick again and Confirm -> applies to live workbook, clears pendingImport, does NOT call onSave
    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [stagedFile], value: 'budget-2026.xlsx' },
      });
    });
    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')).not.toBeNull();

    await act(async () => {
      queryByTestId(ctx.container, 'yudao-io-confirm-import')!.click();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')).toBeNull();
    expect(ctx.workbook.save().sheets['sheet-1']?.name).toBe('预算暂存表');
    expect(ctx.workbook.save().sheets['sheet-1']?.cellData?.[0]?.[0]?.v).toBe(
      'STAGED_BUDGET_2026'
    );
    expect(onSaveSpy).not.toHaveBeenCalled();
    expect(queryByTestId(ctx.container, 'yudao-io-modal')?.textContent).toContain(
      '已应用到当前设计器（未落库，请使用保存操作持久化）'
    );

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });

  it('3. renders exact error banner and switches target + retries immediately for both import and export failures', async () => {
    const ctx = setupTestWorkbench('server');
    const serverImportFailThenPass = vi
      .fn()
      .mockRejectedValueOnce(new Error('后端 POI 解析服务暂时不可用 (HTTP 503)'))
      .mockResolvedValue({
        snapshot: {
          id: 'wb-srv-recovered',
          name: 'Server Recovered',
          sheetOrder: ['srv-s1'],
          sheets: {
            'srv-s1': {
              id: 'srv-s1',
              name: '服务端重试成功表',
              cellData: { 0: { 0: { v: 'SERVER_RETRY_OK', t: CellValueType.STRING } } },
            } as any,
          },
        },
        warnings: ['服务端提示：已跳过宏模块'],
      });
    const serverExportFail = vi
      .fn()
      .mockRejectedValue(new Error('后端导出队列已满 (HTTP 429)'));

    ctx.ioService.setAdapter({
      name: 'flaky-gateway',
      importSheet: serverImportFailThenPass,
      exportSheet: serverExportFail,
    });

    await act(async () => {
      ctx.featureService.openModal('import');
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    // A) Import fails on server -> shows error banner + '切换为「浏览器处理」重试' -> retries selectedImportFile on browser!
    const validBytes = createSampleXlsxBytes('本地降级重试表', 'BROWSER_FALLBACK_OK');
    const validFile = new File([validBytes as BlobPart], 'fallback-test.xlsx');
    const fileInput = queryByTestId(ctx.container, 'yudao-io-file-input')!;

    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [validFile], value: 'fallback-test.xlsx' },
      });
    });

    const importErrBanner = queryByTestId(ctx.container, 'yudao-io-error-banner');
    expect(importErrBanner).not.toBeNull();
    expect(importErrBanner!.textContent).toContain('后端 POI 解析服务暂时不可用 (HTTP 503)');
    const switchToBrowserBtn = queryByTestId(ctx.container, 'yudao-io-switch-retry')!;
    expect(switchToBrowserBtn.textContent).toBe('切换为「浏览器处理」重试');

    await act(async () => {
      switchToBrowserBtn.click();
      await Promise.resolve();
      await Promise.resolve();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-error-banner')).toBeNull();
    const stagedAfterSwitch = queryByTestId(ctx.container, 'yudao-io-staged-result');
    expect(stagedAfterSwitch).not.toBeNull();
    expect(stagedAfterSwitch!.textContent).toContain('浏览器处理');
    expect(stagedAfterSwitch!.textContent).toContain('本地降级重试表');

    // B) Corrupt local file fails on browser -> shows '切换为「服务端处理」重试' -> retries on server!
    const brokenBrowserFile = new File([new Uint8Array([0, 1, 2, 3])], 'corrupt-local.xlsx');
    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [brokenBrowserFile], value: 'corrupt-local.xlsx' },
      });
    });

    expect(queryByTestId(ctx.container, 'yudao-io-error-banner')).not.toBeNull();
    const switchToServerBtn = queryByTestId(ctx.container, 'yudao-io-switch-retry')!;
    expect(switchToServerBtn.textContent).toBe('切换为「服务端处理」重试');

    await act(async () => {
      switchToServerBtn.click();
      await Promise.resolve();
      await Promise.resolve();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-error-banner')).toBeNull();
    const stagedFromServer = queryByTestId(ctx.container, 'yudao-io-staged-result');
    expect(stagedFromServer).not.toBeNull();
    expect(stagedFromServer!.textContent).toContain('服务端处理');
    expect(stagedFromServer!.textContent).toContain('服务端重试成功表');
    expect(queryByTestId(ctx.container, 'yudao-io-warnings')?.textContent).toContain(
      '服务端提示：已跳过宏模块'
    );

    // C) Export fails on server -> shows error banner + '切换为「浏览器处理」重试' -> retries export via browser!
    await act(async () => {
      ctx.featureService.setModalTab('export');
    });
    const exportBtn = queryByTestId(ctx.container, 'yudao-io-export-download')!;
    await act(async () => {
      exportBtn.click();
      await Promise.resolve();
      await Promise.resolve();
    });

    const exportErrBanner = queryByTestId(ctx.container, 'yudao-io-error-banner');
    expect(exportErrBanner).not.toBeNull();
    expect(exportErrBanner!.textContent).toContain('后端导出队列已满 (HTTP 429)');
    const retryExportOnBrowserBtn = queryByTestId(ctx.container, 'yudao-io-switch-retry')!;
    expect(retryExportOnBrowserBtn.textContent).toBe('切换为「浏览器处理」重试');

    await act(async () => {
      retryExportOnBrowserBtn.click();
      await Promise.resolve();
      await Promise.resolve();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-error-banner')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-modal')?.textContent).toContain(
      '已通过 浏览器本地引擎 导出 .xlsx 文件'
    );

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });
});
