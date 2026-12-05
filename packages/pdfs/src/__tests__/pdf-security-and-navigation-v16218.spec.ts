import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  AssignPdfElementLayerCommand,
  bytesToHex,
  createDefaultElement,
  createDefaultPdfUnitData,
  decryptPdfBytes,
  DeleteSelectedPdfElementsCommand,
  encryptPdfBytes,
  exportPdfUnitToBytes,
  FindAndReplacePdfTextCommand,
  importPdfBytesToUnit,
  importPdfSource,
  inspectPdfEncryption,
  type IPdfBookmarkItem,
  type IPdfLayer,
  type IPdfPage,
  IPdfSelectionService,
  md5Bytes,
  PdfElementType,
  PdfImportError,
  PdfSecurityError,
  type PdfUnitModel,
  rc4Bytes,
  RemovePdfLayerCommand,
  ReplacePdfNativeTextCommand,
  SetPdfBookmarksCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfSecurityConfigCommand,
  UniverPdfsPlugin,
  UpdatePdfLayerCommand,
} from '../index';

function createPdfTestHarness() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverPdfsPlugin);
  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  const instanceService = injector.get(IUniverInstanceService);
  const selectionService = injector.get(IPdfSelectionService);

  const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
    UniverInstanceType.UNIVER_PDF,
    { id: 'pdf-v16218-unit', name: 'Enterprise Contract 2026' }
  );
  instanceService.focusUnit(unit.getUnitId());

  return {
    univer,
    commandService,
    instanceService,
    selectionService,
    unit,
  };
}

describe('PDF Security (/Standard RC4-128 & RC4-40), Bookmarks, Layers & Multi-Page Find/Replace (v1.6.218)', () => {
  it('computes RFC 1321 MD5 digests and symmetric RC4 stream cipher in pure browser-safe TypeScript', () => {
    const enc = new TextEncoder();
    expect(bytesToHex(md5Bytes(enc.encode(''))).toLowerCase()).toBe(
      'd41d8cd98f00b204e9800998ecf8427e'
    );
    expect(bytesToHex(md5Bytes(enc.encode('abc'))).toLowerCase()).toBe(
      '900150983cd24fb0d6963f7d28e17f72'
    );
    expect(
      bytesToHex(md5Bytes(enc.encode('ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789'))).toLowerCase()
    ).toBe('d174ab98d277d9f5a5611c2c9f419d9f');

    const key = enc.encode('SecretRc4Key-128');
    const plain = enc.encode('Confidential PDF Stream Payload 2026');
    const cipher = rc4Bytes(key, plain);
    expect(bytesToHex(cipher)).not.toBe(bytesToHex(plain));
    const roundTrip = rc4Bytes(key, cipher);
    expect(new TextDecoder().decode(roundTrip)).toBe('Confidential PDF Stream Payload 2026');
  });

  it('encrypts, inspects, and decrypts Owner-password-only PDFs (empty open password "", permission bitmask round-trip)', async () => {
    const srcUnit = createDefaultPdfUnitData({ name: 'Permissions Protected Report' });
    const pageId = srcUnit.document.pageOrder[0];
    srcUnit.editState.elementsByPage[pageId]['txt-1'] = createDefaultElement(PdfElementType.TEXT, {
      id: 'txt-1',
      content: 'Internal Financial Summary Q4',
      transform: { left: 48, top: 64, width: 260, height: 28 },
    });
    srcUnit.editState.elementOrderByPage[pageId] = ['txt-1'];

    const plainBytes = await exportPdfUnitToBytes(srcUnit);
    expect(inspectPdfEncryption(plainBytes)).toMatchObject({
      encrypted: false,
      requiresOpenPassword: false,
      permissions: {
        print: true,
        copy: true,
        modify: true,
      },
    });

    const ownerOnlyEncrypted = await encryptPdfBytes(plainBytes, {
      enabled: true,
      ownerPassword: 'master-owner-pw-99',
      permissions: {
        print: false,
        copy: false,
        modify: false,
        annotate: true,
        fillForms: true,
        assemble: false,
      },
    });

    const info = inspectPdfEncryption(ownerOnlyEncrypted);
    expect(info.encrypted).toBe(true);
    expect(info.requiresOpenPassword).toBe(false);
    expect(info.filter).toBe('Standard');
    expect(info.version).toBe(2);
    expect(info.revision).toBe(3);
    expect(info.keyLength).toBe(128);
    expect(info.permissions).toMatchObject({
      print: false,
      highResPrint: false,
      copy: false,
      modify: false,
      annotate: true,
      fillForms: true,
      assemble: false,
    });

    // Opens cleanly with empty password "" (or omitted password)
    const decryptedWithEmpty = await decryptPdfBytes(ownerOnlyEncrypted, '');
    expect(inspectPdfEncryption(decryptedWithEmpty).encrypted).toBe(false);
    const loadedDoc = await PDFDocument.load(decryptedWithEmpty);
    expect(loadedDoc.getPageCount()).toBe(1);

    // Also opens cleanly with ownerPassword
    const decryptedWithOwner = await decryptPdfBytes(ownerOnlyEncrypted, 'master-owner-pw-99');
    const imported = await importPdfBytesToUnit(decryptedWithOwner);
    const firstPageSpans = Object.values(imported.editState.nativeTextSpansByPage ?? {})[0] ?? [];
    expect(firstPageSpans.some((s) => s.text.includes('Internal Financial Summary Q4'))).toBe(true);

    // Wrong non-empty password fails with PDF_INVALID_PASSWORD
    await expect(decryptPdfBytes(ownerOnlyEncrypted, 'wrong-guess')).rejects.toMatchObject({
      name: 'PdfSecurityError',
      code: 'PDF_INVALID_PASSWORD',
    });
  });

  it('enforces PDF_PASSWORD_REQUIRED & PDF_INVALID_PASSWORD on User + Owner password PDFs and decrypts cleanly with both passwords (128-bit & 40-bit)', async () => {
    const srcUnit = createDefaultPdfUnitData({ name: 'Confidential Merger Plan' });
    const p1 = srcUnit.document.pageOrder[0];
    const p2 = 'page-second';
    srcUnit.document.pages[p2] = { id: p2, title: 'Page 2', backgroundColor: '#ffffff' };
    srcUnit.document.pageOrder.push(p2);
    srcUnit.editState.elementsByPage[p1] = {
      e1: createDefaultElement(PdfElementType.TEXT, {
        id: 'e1',
        content: 'Page One Secret Clause Alpha',
        transform: { left: 50, top: 70, width: 280, height: 30 },
      }),
    };
    srcUnit.editState.elementOrderByPage[p1] = ['e1'];
    srcUnit.editState.elementsByPage[p2] = {
      e2: createDefaultElement(PdfElementType.TEXT, {
        id: 'e2',
        content: 'Page Two Valuation USD 48,000,000',
        transform: { left: 50, top: 90, width: 300, height: 30 },
      }),
    };
    srcUnit.editState.elementOrderByPage[p2] = ['e2'];

    const basePdfBytes = await exportPdfUnitToBytes(srcUnit);
    const encrypted128 = await encryptPdfBytes(basePdfBytes, {
      enabled: true,
      userPassword: 'open-user-2026',
      ownerPassword: 'admin-owner-2026',
      keyLength: 128,
      permissions: {
        print: true,
        highResPrint: false,
        copy: false,
        modify: false,
      },
    });

    const inspection = inspectPdfEncryption(encrypted128);
    expect(inspection.encrypted).toBe(true);
    expect(inspection.requiresOpenPassword).toBe(true);
    expect(inspection.permissions.print).toBe(true);
    expect(inspection.permissions.highResPrint).toBe(false);
    expect(inspection.permissions.copy).toBe(false);
    expect(inspection.permissions.modify).toBe(false);

    // Rejects missing / empty password with PDF_PASSWORD_REQUIRED
    await expect(decryptPdfBytes(encrypted128)).rejects.toBeInstanceOf(PdfSecurityError);
    await expect(decryptPdfBytes(encrypted128, '')).rejects.toMatchObject({
      code: 'PDF_PASSWORD_REQUIRED',
    });

    // Rejects wrong password with PDF_INVALID_PASSWORD
    await expect(decryptPdfBytes(encrypted128, 'bad-password')).rejects.toMatchObject({
      code: 'PDF_INVALID_PASSWORD',
    });

    // Decrypts cleanly with userPassword
    const decByUser = await decryptPdfBytes(encrypted128, 'open-user-2026');
    const pdfDocUser = await PDFDocument.load(decByUser);
    expect(pdfDocUser.isEncrypted).toBe(false);
    expect(pdfDocUser.getPageCount()).toBe(2);

    // Decrypts cleanly with ownerPassword
    const decByOwner = await decryptPdfBytes(encrypted128, 'admin-owner-2026');
    const importedUnit = await importPdfBytesToUnit(decByOwner);
    expect(importedUnit.document.pageOrder).toHaveLength(2);
    const allTexts = Object.values(importedUnit.editState.nativeTextSpansByPage ?? {})
      .flat()
      .map((s) => s.text)
      .join(' | ');
    expect(allTexts).toContain('Page One Secret Clause Alpha');
    expect(allTexts).toContain('Page Two Valuation USD 48,000,000');

    // Also verifies 40-bit RC4 (V=1, R=2) mode round-trip
    const encrypted40 = await encryptPdfBytes(basePdfBytes, {
      enabled: true,
      userPassword: 'pw40-user',
      ownerPassword: 'pw40-owner',
      keyLength: 40,
    });
    expect(inspectPdfEncryption(encrypted40)).toMatchObject({
      encrypted: true,
      requiresOpenPassword: true,
      version: 1,
      revision: 2,
      keyLength: 40,
    });
    const dec40 = await decryptPdfBytes(encrypted40, 'pw40-owner');
    expect((await PDFDocument.load(dec40)).getPageCount()).toBe(2);
  });

  it('supports end-to-end exportPdfUnitToBytes (unit.security & options.security) -> importPdfBytesToUnit & importPdfSource round-trip with bookmarks and layers', async () => {
    const unit = createDefaultPdfUnitData({
      name: 'Encrypted Engineering Spec',
      layers: [
        { id: 'layer-bg', name: 'Background Grid', visible: true, locked: true, printable: true },
        { id: 'layer-draft', name: 'Draft Notes', visible: false, locked: false, printable: false },
      ],
      bookmarks: [
        {
          id: 'bm-root-1',
          title: 'Chapter 1 Overview',
          pageIndex: 0,
          topPt: 42,
          children: [
            {
              id: 'bm-sub-1',
              title: 'Section 1.1 Scope',
              pageIndex: 0,
              topPt: 180,
            },
          ],
        },
      ],
      security: {
        enabled: true,
        userPassword: 'spec-open-pw',
        ownerPassword: 'spec-owner-pw',
        permissions: { print: true, copy: false, modify: false },
      },
    });
    const pid = unit.document.pageOrder[0];
    unit.editState.elementsByPage[pid]['el-spec'] = createDefaultElement(PdfElementType.TEXT, {
      id: 'el-spec',
      layerId: 'layer-bg',
      content: 'Architecture Blueprint Rev 3.2',
      transform: { left: 40, top: 50, width: 250, height: 26 },
    });
    unit.editState.elementOrderByPage[pid] = ['el-spec'];

    // 1) Export using `unit.security`
    const unitSecBytes = await exportPdfUnitToBytes(unit);
    expect(inspectPdfEncryption(unitSecBytes).requiresOpenPassword).toBe(true);

    await expect(importPdfBytesToUnit(unitSecBytes)).rejects.toMatchObject({
      code: 'PDF_PASSWORD_REQUIRED',
    });
    await expect(importPdfBytesToUnit(unitSecBytes, { password: 'wrong' })).rejects.toMatchObject({
      code: 'PDF_INVALID_PASSWORD',
    });

    const roundTripped = await importPdfBytesToUnit(unitSecBytes, { password: 'spec-open-pw' });
    expect(roundTripped.document.pageOrder).toHaveLength(1);
    expect(roundTripped.bookmarks).toHaveLength(1);
    expect(roundTripped.bookmarks?.[0].title).toBe('Chapter 1 Overview');
    expect(roundTripped.bookmarks?.[0].topPt).toBeCloseTo(42, 1);
    expect(roundTripped.bookmarks?.[0].children?.[0].title).toBe('Section 1.1 Scope');
    expect(roundTripped.layers?.map((l) => l.name)).toEqual(['Background Grid', 'Draft Notes']);
    expect(roundTripped.layers?.[0].visible).toBe(true);
    expect(roundTripped.layers?.[1].visible).toBe(false);
    expect(roundTripped.layers?.[1].printable).toBe(false);

    // 2) Override with `options.security` & verify `importPdfSource`
    const optSecBytes = await exportPdfUnitToBytes(unit, undefined, {
      security: {
        enabled: true,
        userPassword: 'override-pw-777',
        ownerPassword: 'override-owner-888',
      },
    });
    await expect(importPdfSource(optSecBytes)).rejects.toBeInstanceOf(PdfImportError);
    const sourceResult = await importPdfSource(optSecBytes, {
      fileName: 'blueprint.pdf',
      password: 'override-pw-777',
    });
    expect(sourceResult.pageSizes).toHaveLength(1);
  });

  it('executes SetPdfSecurityConfigCommand, nested SetPdfBookmarksCommand, and Layer visibility/lock commands with full Undo/Redo', () => {
    const { univer, commandService, unit, selectionService } = createPdfTestHarness();

    // 1. SetPdfSecurityConfigCommand + Undo/Redo
    expect(
      commandService.syncExecuteCommand(SetPdfSecurityConfigCommand.id, {
        unitId: unit.getUnitId(),
        security: {
          enabled: true,
          userPassword: 'u-123',
          ownerPassword: 'o-456',
          permissions: { print: false, copy: false },
        },
      })
    ).toBe(true);
    expect(unit.getSnapshot().security).toMatchObject({
      enabled: true,
      userPassword: 'u-123',
      ownerPassword: 'o-456',
      permissions: { print: false, copy: false },
    });

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getSnapshot().security).toBeUndefined();

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(unit.getSnapshot().security?.userPassword).toBe('u-123');

    // 2. SetPdfBookmarksCommand nested tree + Undo/Redo
    const nestedBookmarks: IPdfBookmarkItem[] = [
      {
        id: 'bm-1',
        title: 'Part I',
        pageIndex: 0,
        topPt: 36,
        children: [
          { id: 'bm-1-1', title: 'Clause 1.1', pageIndex: 0, topPt: 120 },
          { id: 'bm-1-2', title: 'Clause 1.2', pageIndex: 0, topPt: 260 },
        ],
      },
    ];
    expect(
      commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
        unitId: unit.getUnitId(),
        bookmarks: nestedBookmarks,
      })
    ).toBe(true);
    expect(unit.getSnapshot().bookmarks).toEqual(nestedBookmarks);
    expect(unit.getSnapshot().metadata?.bookmarks).toEqual(nestedBookmarks);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getSnapshot().bookmarks).toBeUndefined();
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(unit.getSnapshot().bookmarks?.[0].children).toHaveLength(2);

    // 3. AddPdfLayerCommand / AssignPdfElementLayerCommand / UpdatePdfLayerCommand (visible + locked) / RemovePdfLayerCommand
    let createdLayer: IPdfLayer | null = null;
    expect(
      commandService.syncExecuteCommand(AddPdfLayerCommand.id, {
        unitId: unit.getUnitId(),
        layer: { name: 'Seal Layer', visible: true, locked: false, printable: true },
        onCreated: (l: IPdfLayer) => {
          createdLayer = l;
        },
      })
    ).toBe(true);
    expect(createdLayer).not.toBeNull();
    const layerId = createdLayer!.id;

    expect(
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.TEXT,
        element: { id: 'seal-el', content: 'Official Seal' },
      })
    ).toBe(true);
    const pageId = unit.getPageOrder()[0];

    expect(
      commandService.syncExecuteCommand(AssignPdfElementLayerCommand.id, {
        unitId: unit.getUnitId(),
        pageId,
        elementIds: ['seal-el'],
        layerId,
      })
    ).toBe(true);
    expect(unit.getElement(pageId, 'seal-el')?.layerId).toBe(layerId);

    // Lock the layer -> element becomes locked (`unit.isElementLocked`) and protected from deletion!
    expect(
      commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
        unitId: unit.getUnitId(),
        layerId,
        patch: { visible: false, locked: true, printable: false },
      })
    ).toBe(true);
    const updatedLayer = unit.getLayers().find((l) => l.id === layerId)!;
    expect(updatedLayer).toMatchObject({ visible: false, locked: true, printable: false });
    expect(unit.isElementLocked(unit.getElement(pageId, 'seal-el')!)).toBe(true);

    selectionService.selectElements(['seal-el']);
    expect(commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id)).toBe(false);
    expect(unit.getElement(pageId, 'seal-el')).toBeDefined();

    // Remove layer -> detaches layerId cleanly and supports Undo
    expect(
      commandService.syncExecuteCommand(RemovePdfLayerCommand.id, {
        unitId: unit.getUnitId(),
        layerId,
      })
    ).toBe(true);
    expect(unit.getLayers()).toHaveLength(0);
    expect(unit.getElement(pageId, 'seal-el')?.layerId).toBeUndefined();

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getLayers()).toHaveLength(1);
    expect(unit.getElement(pageId, 'seal-el')?.layerId).toBe(layerId);

    univer.dispose();
  });

  it('executes multi-page FindAndReplacePdfTextCommand & ReplacePdfNativeTextCommand across elements and native spans with Undo/Redo', () => {
    const { univer, commandService, unit } = createPdfTestHarness();

    const p1 = unit.getPageOrder()[0];
    let p2 = '';
    commandService.syncExecuteCommand(AddPdfPageCommand.id, {
      onCreated: (created: IPdfPage) => {
        p2 = created.id;
      },
    });
    expect(unit.getPageOrder()).toEqual([p1, p2]);

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: p1,
      elementType: PdfElementType.TEXT,
      element: { id: 'p1-txt', content: 'Vendor: Acme Corp (ACME)' },
    });
    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: p2,
      elementType: PdfElementType.TEXT,
      element: { id: 'p2-txt', content: 'Payable to Acme Corp within 30 days' },
    });

    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: unit.getUnitId(),
      nativeTextSpansByPage: {
        [p1]: [],
        [p2]: [
          {
            id: 'native-span-p2',
            pageId: p2,
            pageIndex: 1,
            text: 'Signed by Acme Corp Representative',
            left: 60,
            top: 320,
            width: 220,
            height: 18,
            fontSize: 11,
          },
        ],
      },
    });

    let replacedTotal = 0;
    expect(
      commandService.syncExecuteCommand(FindAndReplacePdfTextCommand.id, {
        unitId: unit.getUnitId(),
        query: 'Acme',
        replacement: 'Starlight',
        matchCase: false,
        includeNativeText: true,
        onResult: (count: number) => {
          replacedTotal = count;
        },
      })
    ).toBe(true);

    // 2 matches in p1-txt ('Acme' + 'ACME'), 1 in p2-txt, 1 in native-span-p2 => 4 total
    expect(replacedTotal).toBe(4);
    expect((unit.getElement(p1, 'p1-txt') as any).content).toBe('Vendor: Starlight Corp (Starlight)');
    expect((unit.getElement(p2, 'p2-txt') as any).content).toBe('Payable to Starlight Corp within 30 days');

    const p2Elements = unit.getPageElementsOrdered(p2);
    const promoted = p2Elements.find((e) => e.metadata?.promotedFromNativeSpanId === 'native-span-p2');
    expect(promoted).toBeDefined();
    expect((promoted as any).content).toBe('Signed by Starlight Corp Representative');

    // Undo restores all elements and native span suppression cleanly
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect((unit.getElement(p1, 'p1-txt') as any).content).toBe('Vendor: Acme Corp (ACME)');
    expect((unit.getElement(p2, 'p2-txt') as any).content).toBe('Payable to Acme Corp within 30 days');
    expect(
      unit.getPageElementsOrdered(p2).some((e) => e.metadata?.promotedFromNativeSpanId === 'native-span-p2')
    ).toBe(false);

    // Single native span replace via ReplacePdfNativeTextCommand + Undo/Redo
    expect(
      commandService.syncExecuteCommand(ReplacePdfNativeTextCommand.id, {
        unitId: unit.getUnitId(),
        spanId: 'native-span-p2',
        newText: 'Signed by Horizon Group Representative',
      })
    ).toBe(true);
    expect(
      unit
        .getPageElementsOrdered(p2)
        .some((e) => (e as any).content === 'Signed by Horizon Group Representative')
    ).toBe(true);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(false);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(
      unit
        .getPageElementsOrdered(p2)
        .some((e) => (e as any).content === 'Signed by Horizon Group Representative')
    ).toBe(false);

    univer.dispose();
  });
});
