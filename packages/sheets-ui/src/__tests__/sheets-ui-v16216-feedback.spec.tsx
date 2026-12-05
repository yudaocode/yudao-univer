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
  ApplyImportedWorkbookDataCommand,
  exportXlsxBytes,
  ISheetIoService,
  UniverSheetsExtPlugin,
} from '@yudaocode/univer-sheets';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  ImportSheetFileOperation,
  type ISheetIoModalConfig,
  ISheetsUIFeatureService,
  OpenSheetIoModalOperation,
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
    appVersion: '1.6.216',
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

describe('v1.6.216 Sheets UI Feedback Suite (D4 Race/Apply Guards, U3 AbortSignal & U10 Compact IO Modal)', () => {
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

  function setupWorkbench(options?: {
    defaultIoTarget?: 'auto' | 'browser' | 'server';
    ioModal?: ISheetIoModalConfig;
  }) {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin, {
      defaultIoTarget: options?.defaultIoTarget,
    });

    const injector = univer.__getInjector();
    injector.add([
      ISheetsUIFeatureService,
      {
        useFactory: () =>
          new SheetsUIFeatureService(
            { datasetBinding: true, printTemplate: true },
            options?.ioModal
          ),
      },
    ]);

    const cmdService = injector.get(ICommandService);
    cmdService.registerCommand(OpenSheetModalOperation);
    cmdService.registerCommand(OpenSheetIoModalOperation);
    cmdService.registerCommand(ImportSheetFileOperation);

    const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-live',
        name: 'Live Workbook',
        sheetOrder: ['orig-1'],
        sheets: {
          'orig-1': {
            id: 'orig-1',
            name: '原始工作表',
            cellData: {
              0: { 0: { v: 'UNTOUCHED_LIVE_VALUE', t: CellValueType.STRING } },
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

  it('D4 (Race Guard): ignores stale out-of-order import resolutions/rejections and aborts in-flight imports on new file or close', async () => {
    const ctx = setupWorkbench({ defaultIoTarget: 'server' });

    const signalsSeen: Array<AbortSignal | undefined> = [];
    let resolveReqA!: (val: any) => void;
    let resolveReqB!: (val: any) => void;
    let callIdx = 0;

    ctx.ioService.setAdapter({
      name: 'race-server',
      importSheet: (file, importCtx) => {
        signalsSeen.push(importCtx.signal);
        callIdx += 1;
        if (callIdx === 1) {
          return new Promise((resolve) => {
            resolveReqA = resolve;
          });
        }
        return new Promise((resolve) => {
          resolveReqB = resolve;
        });
      },
    });

    await act(async () => {
      ctx.featureService.openModal('import');
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    const fileInput = queryByTestId(ctx.container, 'yudao-io-file-input')!;
    const fileA = new File([new Uint8Array([1, 2])], 'slow-first.xlsx');
    const fileB = new File([new Uint8Array([3, 4])], 'fast-second.xlsx');

    // Start request A
    await act(async () => {
      getReactProps(fileInput)?.onChange?.({
        target: { files: [fileA], value: 'slow-first.xlsx' },
      });
      await Promise.resolve();
    });
    expect(signalsSeen).toHaveLength(1);
    expect(signalsSeen[0]?.aborted).toBe(false);

    // Start request B before request A settles -> request A's AbortSignal must abort immediately!
    await act(async () => {
      getReactProps(fileInput)?.onChange?.({
        target: { files: [fileB], value: 'fast-second.xlsx' },
      });
      await Promise.resolve();
    });
    expect(signalsSeen).toHaveLength(2);
    expect(signalsSeen[0]?.aborted).toBe(true);
    expect(signalsSeen[1]?.aborted).toBe(false);

    // Resolve request B first
    await act(async () => {
      resolveReqB({
        snapshot: {
          id: 'wb-b',
          name: 'B',
          sheetOrder: ['sb'],
          sheets: {
            sb: {
              id: 'sb',
              name: '新鲜文件B工作表',
              cellData: { 0: { 0: { v: 'FRESH_B', t: CellValueType.STRING } } },
            },
          },
        },
      });
      await Promise.resolve();
      await Promise.resolve();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')?.textContent).toContain(
      'fast-second.xlsx'
    );
    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')?.textContent).toContain(
      '新鲜文件B工作表'
    );

    // Now stale request A resolves late -> MUST be completely ignored!
    await act(async () => {
      resolveReqA({
        snapshot: {
          id: 'wb-a',
          name: 'A',
          sheetOrder: ['sa'],
          sheets: {
            sa: {
              id: 'sa',
              name: '过期文件A工作表',
              cellData: { 0: { 0: { v: 'STALE_A', t: CellValueType.STRING } } },
            },
          },
        },
      });
      await Promise.resolve();
      await Promise.resolve();
    });

    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')?.textContent).toContain(
      'fast-second.xlsx'
    );
    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')?.textContent).not.toContain(
      '过期文件A工作表'
    );
    expect(queryByTestId(ctx.container, 'yudao-io-error-banner')).toBeNull();

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });

  it('D4 (Confirm Guard): rejects applying empty sheets: {} or failed ApplyImportedWorkbookDataCommand without touching live workbook', async () => {
    const ctx = setupWorkbench({ defaultIoTarget: 'server' });

    let mode: 'empty-sheets' | 'valid' = 'empty-sheets';
    ctx.ioService.setAdapter({
      name: 'broken-snapshot-server',
      importSheet: async () => {
        if (mode === 'empty-sheets') {
          return {
            snapshot: {
              id: 'wb-empty',
              name: 'Empty Sheets',
              sheetOrder: [],
              sheets: {} as Record<string, any>,
            },
          };
        }
        return {
          snapshot: {
            id: 'wb-valid',
            name: 'Valid Sheets',
            sheetOrder: ['sv'],
            sheets: {
              sv: {
                id: 'sv',
                name: '有效导入表',
                cellData: { 0: { 0: { v: 'NEW_DATA', t: CellValueType.STRING } } },
              } as any,
            },
          },
        };
      },
    });

    await act(async () => {
      ctx.featureService.openModal('import');
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    const fileInput = queryByTestId(ctx.container, 'yudao-io-file-input')!;
    const emptyFile = new File([new Uint8Array([1])], 'empty-sheets.xlsx');

    // Case 1: Staged snapshot has empty `sheets: {}`
    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [emptyFile], value: 'empty-sheets.xlsx' },
      });
    });

    expect(queryByTestId(ctx.container, 'yudao-io-staged-result')).not.toBeNull();
    await act(async () => {
      queryByTestId(ctx.container, 'yudao-io-confirm-import')!.click();
    });

    const errBanner1 = queryByTestId(ctx.container, 'yudao-io-error-banner');
    expect(errBanner1).not.toBeNull();
    expect(errBanner1!.textContent).toContain('不包含任何有效工作表');
    expect(queryByTestId(ctx.container, 'yudao-io-modal')?.textContent).not.toContain(
      '已应用到当前设计器'
    );
    expect(ctx.workbook.save().sheets['orig-1']?.cellData?.[0]?.[0]?.v).toBe(
      'UNTOUCHED_LIVE_VALUE'
    );

    // Case 2: Valid staged snapshot, but ApplyImportedWorkbookDataCommand returns false
    mode = 'valid';
    const origSyncExec = ctx.cmdService.syncExecuteCommand.bind(ctx.cmdService);
    const execSpy = vi
      .spyOn(ctx.cmdService, 'syncExecuteCommand')
      .mockImplementation((id: string, params?: any, options?: any) => {
        if (id === ApplyImportedWorkbookDataCommand.id) {
          return false;
        }
        return origSyncExec(id, params, options);
      });

    const validFile = new File([new Uint8Array([2])], 'failed-command-attempt.xlsx');
    await act(async () => {
      await getReactProps(fileInput)?.onChange?.({
        target: { files: [validFile], value: 'failed-command-attempt.xlsx' },
      });
    });

    await act(async () => {
      queryByTestId(ctx.container, 'yudao-io-confirm-import')!.click();
    });

    expect(execSpy).toHaveBeenCalledWith(
      ApplyImportedWorkbookDataCommand.id,
      expect.objectContaining({ unitId: ctx.workbook.getUnitId() })
    );
    const errBanner2 = queryByTestId(ctx.container, 'yudao-io-error-banner');
    expect(errBanner2).not.toBeNull();
    expect(errBanner2!.textContent).toContain('无法写入当前工作簿');
    expect(queryByTestId(ctx.container, 'yudao-io-modal')?.textContent).not.toContain(
      '已应用到当前设计器'
    );
    expect(ctx.workbook.save().sheets['orig-1']?.cellData?.[0]?.[0]?.v).toBe(
      'UNTOUCHED_LIVE_VALUE'
    );
    execSpy.mockRestore();

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });

  it('U3: ImportSheetFileOperation with AbortSignal rejects with AbortError and never mutates live workbook', async () => {
    const ctx = setupWorkbench({ defaultIoTarget: 'server' });
    ctx.ioService.setAdapter({
      name: 'slow-import-op',
      importSheet: async () => {
        await new Promise((r) => setTimeout(r, 150));
        return {
          snapshot: {
            id: 'wb-late',
            name: 'Late',
            sheetOrder: ['s-late'],
            sheets: {
              's-late': {
                id: 's-late',
                name: 'LateSheet',
                cellData: { 0: { 0: { v: 'SHOULD_NOT_APPLY', t: CellValueType.STRING } } },
              } as any,
            },
          },
        };
      },
    });

    const ctrl = new AbortController();
    const sampleBytes = createSampleXlsxBytes('LateSheet', 'SHOULD_NOT_APPLY');
    const file = new File([sampleBytes as BlobPart], 'abortable.xlsx');

    const opPromise = ctx.cmdService.executeCommand(ImportSheetFileOperation.id, {
      file,
      target: 'server',
      signal: ctrl.signal,
    });
    setTimeout(() => ctrl.abort(), 15);

    await expect(opPromise).rejects.toMatchObject({ name: 'AbortError' });
    expect(ctx.workbook.save().sheets['orig-1']?.cellData?.[0]?.[0]?.v).toBe(
      'UNTOUCHED_LIVE_VALUE'
    );
    expect(ctx.workbook.save().sheets['s-late']).toBeUndefined();

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });

  it('U10: supports plugin-level ioModal compact config and per-invocation OpenSheetIoModalOperation overrides', async () => {
    const ctx = setupWorkbench({
      ioModal: {
        tabs: ['import'],
        defaultTab: 'import',
        showPipelineBadge: false,
      },
    });

    await act(async () => {
      ctx.featureService.openModal();
      ctx.root.render(React.createElement(ctx.ConnectedModal));
    });

    // Plugin-level compact import-only mode: ONLY import tab is rendered, pipeline badge & export controls hidden!
    expect(queryByTestId(ctx.container, 'yudao-io-tab-import')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-tab-export')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-tab-print')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-tab-json')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pipeline-badge')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pick-file')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-export-download')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-quick-export-bar')).toBeNull();

    // Per-invocation override via OpenSheetIoModalOperation: compact export-only with pipeline badge enabled
    await act(async () => {
      ctx.cmdService.syncExecuteCommand(OpenSheetIoModalOperation.id, {
        initialTab: 'export',
        tabs: ['export'],
        showPipelineBadge: true,
      });
    });

    expect(ctx.featureService.getModalTab()).toBe('export');
    expect(queryByTestId(ctx.container, 'yudao-io-tab-export')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-tab-import')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pipeline-badge')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-export-download')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pick-file')).toBeNull();

    // Closing and re-opening without per-invocation overrides restores plugin-level ioModal config
    await act(async () => {
      queryByTestId(ctx.container, 'yudao-io-close-btn')!.click();
    });
    expect(ctx.featureService.isModalOpen()).toBe(false);

    await act(async () => {
      ctx.cmdService.syncExecuteCommand(OpenSheetIoModalOperation.id);
    });
    expect(ctx.featureService.getModalTab()).toBe('import');
    expect(queryByTestId(ctx.container, 'yudao-io-tab-import')).not.toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-tab-export')).toBeNull();
    expect(queryByTestId(ctx.container, 'yudao-io-pipeline-badge')).toBeNull();

    await act(async () => {
      ctx.root.unmount();
    });
    ctx.univer.dispose();
  });
});
