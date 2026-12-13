import { Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { type IFindReplaceProvider, IFindReplaceService } from '@univerjs/find-replace';
import { UniverDocsExtPlugin } from '@yudaocode/univer-docs';
import '@univerjs/docs/facade';
import '@yudaocode/univer-docs/facade';
import { describe, expect, it } from 'vitest';
import {
  CollaborationStatus,
  createRuntimeSocket,
  IChartDataSourceRuntimeService,
  IRuntimeNetworkService,
  IStaticResourceCatalogService,
  UniverChartEmbedPlugin,
  UniverDocsAdvancedPreset,
  UniverDocsCollaborationPreset,
  UniverNetworkPlugin,
  UniverResourcesPlugin,
  UniverSheetsAdvancedPreset,
  UniverSheetsCollaborationPreset,
} from '../index';
import { ensureDocsFindReplaceProviderRegistered } from '../docs-find-replace-provider';

describe('v1.6.303 Shared Runtime Presets, DI Services, Loopback Socket & Collab Flush Parity', () => {
  it('registers real DI services in UniverNetworkPlugin, UniverResourcesPlugin, and UniverChartEmbedPlugin', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverNetworkPlugin);
    univer.registerPlugin(UniverResourcesPlugin);
    univer.registerPlugin(UniverChartEmbedPlugin);

    const injector = univer.__getInjector();
    expect(injector.has(IRuntimeNetworkService)).toBe(true);
    expect(injector.has(IStaticResourceCatalogService)).toBe(true);
    expect(injector.has(IChartDataSourceRuntimeService)).toBe(true);

    const catalog = injector.get(IStaticResourceCatalogService);
    expect(catalog.listPacks().length).toBeGreaterThan(0);

    const api = FUniver.newAPI(univer);
    expect(api.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');
    univer.dispose();
  });

  it('installs UniverSheetsAdvancedPreset, UniverDocsAdvancedPreset, and CollaborationPresets idempotently', () => {
    const uSheets = new Univer();
    const sheetsPreset = UniverSheetsAdvancedPreset({ enforceWatermark: true });
    sheetsPreset.install(uSheets);
    sheetsPreset.install(uSheets);
    expect(uSheets.__getInjector().has(IRuntimeNetworkService)).toBe(true);
    expect(uSheets.__getInjector().has(IStaticResourceCatalogService)).toBe(true);
    expect(uSheets.__getInjector().has(IChartDataSourceRuntimeService)).toBe(true);
    uSheets.dispose();

    const uDocs = new Univer();
    const docsPreset = UniverDocsAdvancedPreset();
    docsPreset.install(uDocs);
    docsPreset.install(uDocs);
    expect(uDocs.__getInjector().has(IRuntimeNetworkService)).toBe(true);
    uDocs.dispose();

    const uCollab = new Univer();
    UniverSheetsCollaborationPreset({ offlineEditing: true }).install(uCollab);
    UniverDocsCollaborationPreset({ enableHistoryUI: true }).install(uCollab);
    expect(uCollab.__getInjector().has(IRuntimeNetworkService)).toBe(true);
    uCollab.dispose();
  });

  it('routes messages between LocalLoopbackSocket peers on memory:// rooms and supports echo://', async () => {
    const peerA = createRuntimeSocket('memory://room-v16303');
    const peerB = createRuntimeSocket('memory://room-v16303');
    const receivedByB: string[] = [];
    peerB.addEventListener?.('message', (evt: { data: string }) => {
      receivedByB.push(evt.data);
    });

    peerA.send(JSON.stringify({ op: 'ping', seq: 1 }));
    await Promise.resolve();
    await Promise.resolve();
    expect(receivedByB).toEqual([JSON.stringify({ op: 'ping', seq: 1 })]);

    peerA.close();
    peerB.close();

    const echoSock = createRuntimeSocket('memory://echo-v16303');
    const echoed: string[] = [];
    echoSock.onmessage = (evt) => echoed.push(evt.data);
    echoSock.send('hello-echo');
    await Promise.resolve();
    await Promise.resolve();
    expect(echoed).toEqual(['hello-echo']);
    echoSock.close();
  });

  it('honors timeoutMs and boundClient draining in FCollaboration.flush()', async () => {
    const univer = new Univer();
    const api = FUniver.newAPI(univer);
    const collab = api.getCollaboration();

    let pending = 2;
    let statusCb: ((st: any) => void) | null = null;
    collab.bindRealtimeClient('unit-flush-1', {
      isOffline: () => false,
      getPendingCount: () => pending,
      getOnlineCollaborators: () => [],
      onStatusChange: (cb: any) => {
        statusCb = cb;
        return () => {
          statusCb = null;
        };
      },
      onPresenceChange: () => () => {},
    } as any);

    expect(collab.getCollaborationStatus('unit-flush-1')).toBe(CollaborationStatus.PENDING);

    // Timeout before pending drains -> false
    const timedOut = await collab.flush('unit-flush-1', { timeoutMs: 15 });
    expect(timedOut).toBe(false);

    // Drain asynchronously -> true
    setTimeout(() => {
      pending = 0;
      statusCb?.({ offline: false, pendingCount: 0 });
    }, 10);
    const ok = await collab.flush('unit-flush-1', { timeoutMs: 500 });
    expect(ok).toBe(true);
    expect(collab.getCollaborationStatus('unit-flush-1')).toBe(CollaborationStatus.SYNCED);

    univer.dispose();
  });

  it('registers RuntimeDocsFindModel via shared ensureDocsFindReplaceProviderRegistered', async () => {
    const univer = new Univer();
    const registeredProviders = new Set<IFindReplaceProvider>();
    univer.__getInjector().add([
      IFindReplaceService,
      {
        useValue: {
          getProviders: () => registeredProviders,
          registerFindReplaceProvider: (provider: IFindReplaceProvider) => {
            registeredProviders.add(provider);
            return { dispose: () => registeredProviders.delete(provider) };
          },
        } as unknown as IFindReplaceService,
      },
    ]);
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    ensureDocsFindReplaceProviderRegistered(univer);
    // Calling twice is idempotent
    ensureDocsFindReplaceProviderRegistered(univer);

    const api = FUniver.newAPI(univer);
    const doc = api.createDocument({
      id: 'doc-find-1',
      body: {
        dataStream: 'Alpha Beta Alpha\r\n',
        paragraphs: [{ startIndex: 16, paragraphId: 'p-find-1' }],
        sectionBreaks: [{ startIndex: 17, sectionId: 's-find-1' }],
      },
    });

    const providers = Array.from(registeredProviders);
    expect(providers.length).toBe(1);
    const models = await providers[0].find({
      findString: 'Alpha',
      caseSensitive: true,
      matchesTheWholeWord: false,
    } as any);
    expect(models).toHaveLength(1);
    expect(models[0].getMatches()).toHaveLength(2);
    await models[0].replace('Omega');
    expect(doc.save().body?.dataStream).toContain('Omega Beta Alpha');

    univer.dispose();
  });
});
