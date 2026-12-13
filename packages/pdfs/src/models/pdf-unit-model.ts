import { generateRandomId, Tools, UnitModel, UniverInstanceType } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  type IPdfAssetStore,
  type IPdfAttachment,
  type IPdfBookmarkItem,
  type IPdfDisplayList,
  type IPdfDocument,
  type IPdfLayer,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfResourceBinding,
  type IPdfSecurityConfig,
  type IPdfSecurityPermissions,
  type IPdfSignatureEnvelope,
  type IPdfSourceDocumentRef,
  type IPdfStyleStore,
  type IPdfTextStory,
  type IPdfUnitData,
  type IPdfUnitMetadata,
  PDF_PAGE_PRESETS,
  PdfElementType,
  PdfObjectType,
  ptToEmu,
  UNIVER_PDF_SCHEMA,
  UNIVER_PDF_SCHEMA_VERSION,
} from '../types/pdf-data';

export function createDefaultPdfUnitData(partial?: Partial<IPdfUnitData>): IPdfUnitData {
  const unitId = partial?.id || `pdf-${generateRandomId(6)}`;
  const defaultPageId = `page-${generateRandomId(6)}`;

  const hasPages =
    partial?.document?.pageOrder &&
    partial.document.pageOrder.length > 0 &&
    partial.document.pages &&
    Object.keys(partial.document.pages).length > 0;

  const pageSize: IPdfPageSize = partial?.document?.pageSize
    ? { ...partial.document.pageSize }
    : { ...PDF_PAGE_PRESETS.A4 };

  const pages: Record<string, IPdfPage> = hasPages
    ? Tools.deepClone(partial!.document!.pages)
    : {
        [defaultPageId]: {
          id: defaultPageId,
          title: 'Page 1',
          backgroundColor: '#ffffff',
        },
      };

  const pageOrder: string[] = hasPages ? [...partial!.document!.pageOrder] : [defaultPageId];

  const elementsByPage: Record<string, Record<string, IPdfPageElement>> = {};
  const elementOrderByPage: Record<string, string[]> = {};

  for (const pid of pageOrder) {
    const rawElements = partial?.editState?.elementsByPage?.[pid] ?? {};
    elementsByPage[pid] = Tools.deepClone(rawElements);
    const rawOrder = partial?.editState?.elementOrderByPage?.[pid];
    elementOrderByPage[pid] = rawOrder ? [...rawOrder] : Object.keys(rawElements);
  }

  return {
    schema: UNIVER_PDF_SCHEMA,
    schemaVersion: partial?.schemaVersion ?? UNIVER_PDF_SCHEMA_VERSION,
    id: unitId,
    rev: partial?.rev ?? 1,
    name: partial?.name ?? 'Untitled PDF',
    locale: partial?.locale,
    sourceDocumentRef: partial?.sourceDocumentRef ? Tools.deepClone(partial.sourceDocumentRef) : undefined,
    document: {
      pageSize,
      ...(partial?.document?.margins ? { margins: [...partial.document.margins] } : {}),
      ...(partial?.document?.metadata ? { metadata: Tools.deepClone(partial.document.metadata) } : {}),
      pages,
      pageOrder,
    },
    ...(partial?.documentShell !== undefined ? { documentShell: Tools.deepClone(partial.documentShell) } : {}),
    editState: {
      elementsByPage,
      elementOrderByPage,
      suppressedSourceIds: partial?.editState?.suppressedSourceIds
        ? [...partial.editState.suppressedSourceIds]
        : undefined,
      nativeTextSpansByPage: partial?.editState?.nativeTextSpansByPage
        ? Tools.deepClone(partial.editState.nativeTextSpansByPage)
        : partial?.metadata?.nativeTextSpansByPage
          ? Tools.deepClone(partial.metadata.nativeTextSpansByPage)
          : undefined,
    },
    ...(partial?.fragmentBindings !== undefined
      ? { fragmentBindings: Tools.deepClone(partial.fragmentBindings) }
      : {}),
    ...(partial?.capabilityReport !== undefined
      ? { capabilityReport: Tools.deepClone(partial.capabilityReport) }
      : {}),
    ...(partial?.fragmentIndex !== undefined
      ? { fragmentIndex: Tools.deepClone(partial.fragmentIndex) }
      : {}),
    ...(partial?.layers !== undefined ? { layers: Tools.deepClone(partial.layers) } : {}),
    ...(partial?.bookmarks !== undefined
      ? { bookmarks: Tools.deepClone(partial.bookmarks) }
      : partial?.metadata?.bookmarks !== undefined
        ? { bookmarks: Tools.deepClone(partial.metadata.bookmarks) }
        : {}),
    ...(partial?.attachments !== undefined ? { attachments: Tools.deepClone(partial.attachments) } : {}),
    ...(partial?.security !== undefined
      ? { security: Tools.deepClone(partial.security) }
      : partial?.metadata?.security !== undefined
        ? { security: Tools.deepClone(partial.metadata.security) }
        : {}),
    ...(partial?.securityPermissions !== undefined
      ? { securityPermissions: Tools.deepClone(partial.securityPermissions) }
      : {}),
    ...(partial?.signatureEnvelope !== undefined
      ? { signatureEnvelope: Tools.deepClone(partial.signatureEnvelope) }
      : {}),
    ...(partial?.pdfACompliant !== undefined ? { pdfACompliant: partial.pdfACompliant } : {}),
    ...(partial?.accessibilityTagged !== undefined ? { accessibilityTagged: partial.accessibilityTagged } : {}),
    resourceBindings: partial?.resourceBindings ? Tools.deepClone(partial.resourceBindings) : {},
    metadata: partial?.metadata ? Tools.deepClone(partial.metadata) : {},
  };
}

export interface IPdfUnitPropsPatch {
  name?: string;
  pageSize?: IPdfPageSize;
  sourceDocumentRef?: IPdfSourceDocumentRef | null;
  resourceBindings?: Record<string, IPdfResourceBinding>;
  replaceResourceBindings?: boolean;
  metadata?: IPdfUnitMetadata;
  replaceMetadata?: boolean;
  document?: IPdfDocument;
  editState?: IPdfUnitData['editState'];
  layers?: IPdfLayer[] | null;
  bookmarks?: IPdfBookmarkItem[] | null;
  attachments?: IPdfAttachment[] | null;
  security?: IPdfSecurityConfig | null;
  securityPermissions?: IPdfSecurityPermissions | null;
  signatureEnvelope?: IPdfSignatureEnvelope | null;
  pdfACompliant?: boolean | null;
  accessibilityTagged?: boolean | null;
}

export class PdfUnitModel extends UnitModel<IPdfUnitData, UniverInstanceType.UNIVER_PDF> {
  override readonly type = UniverInstanceType.UNIVER_PDF;

  private _snapshot: IPdfUnitData;
  private readonly _name$: BehaviorSubject<string>;
  override readonly name$: Observable<string>;

  private readonly _snapshotChanged$ = new Subject<IPdfUnitData>();
  readonly snapshotChanged$: Observable<IPdfUnitData> = this._snapshotChanged$.asObservable();

  constructor(snapshot?: Partial<IPdfUnitData>) {
    super();
    this._snapshot = createDefaultPdfUnitData(snapshot);
    this._name$ = new BehaviorSubject<string>(this._snapshot.name);
    this.name$ = this._name$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._name$.complete();
    this._snapshotChanged$.complete();
  }

  override getUnitId(): string {
    return this._snapshot.id;
  }

  override setName(name: string): void {
    this._snapshot.name = name;
    this._name$.next(name);
    this._notifyChange();
  }

  getName(): string {
    return this._snapshot.name;
  }

  override getSnapshot(): IPdfUnitData {
    return this._snapshot;
  }

  /**
   * Returns immutable baseline document structure (matching Univer PDFs public API `pdf.getDocument()`).
   */
  getDocument(): IPdfDocument {
    return this.getMaterializedDocument();
  }

  /**
   * Materializes the normalized `IPdfDocument` view (combining baseline `document` with durable `editState`
   * into `objects`, `displayLists`, `textStories`, `assets`, `styles`, `sources`, `edits`, and `exportPlan`).
   */
  getMaterializedDocument(): IPdfDocument {
    const snap = this._snapshot;
    const baseDoc = Tools.deepClone(snap.document);
    const objects: Record<string, Record<string, unknown>> = {
      ...(baseDoc.objects ?? {}),
    };
    const displayLists: Record<string, IPdfDisplayList> = {
      ...(baseDoc.displayLists ?? {}),
    };
    const textStories: Record<string, IPdfTextStory> = {
      ...(baseDoc.textStories ?? {}),
    };
    const fonts: Record<string, Record<string, unknown>> = {
      ...(baseDoc.assets?.fonts ?? {}),
    };
    const images: Record<string, Record<string, unknown>> = {
      ...(baseDoc.assets?.images ?? {}),
    };
    const textStyles: Record<string, Record<string, unknown>> = {
      ...(baseDoc.styles?.text ?? {}),
    };
    const tableStyles: Record<string, Record<string, unknown>> = {
      ...(baseDoc.styles?.table ?? {}),
    };

    const suppressedSet = new Set(snap.editState.suppressedSourceIds ?? []);
    const nativeByPage =
      snap.editState.nativeTextSpansByPage ?? snap.metadata?.nativeTextSpansByPage ?? {};

    for (const pageId of snap.document.pageOrder) {
      const dlId = `dl-${pageId}`;
      const ops: Array<Record<string, unknown>> = [];
      for (const ns of nativeByPage[pageId] ?? []) {
        if (!ns.suppressed && !suppressedSet.has(ns.id)) {
          ops.push({
            id: ns.id,
            type: 'text',
            text: ns.text,
            boundsPt: { left: ns.left, top: ns.top, width: ns.width, height: ns.height },
            boundsEmu: {
              left: ptToEmu(ns.left),
              top: ptToEmu(ns.top),
              width: ptToEmu(ns.width),
              height: ptToEmu(ns.height),
            },
            fontSize: ns.fontSize,
          });
        }
      }

      const pageElements = this.getPageElementsOrdered(pageId);
      for (const el of pageElements) {
        const objectType =
          el.type === PdfElementType.TEXT && el.metadata?.isParagraph === true
            ? PdfObjectType.PARAGRAPH
            : el.type === PdfElementType.LINE
              ? PdfObjectType.DIVIDER
              : el.type;

        objects[el.id] = {
          id: el.id,
          pageId,
          type: objectType,
          boundsPt: Tools.deepClone(el.transform),
          boundsEmu: {
            left: ptToEmu(el.transform.left),
            top: ptToEmu(el.transform.top),
            width: ptToEmu(el.transform.width),
            height: ptToEmu(el.transform.height),
          },
          data: Tools.deepClone(el),
        };

        ops.push({
          id: `op-${el.id}`,
          objectId: el.id,
          type: objectType,
        });

        if (el.type === PdfElementType.TEXT) {
          const ff = el.style?.fontFamily;
          if (ff) {
            fonts[ff] = { id: ff, family: ff };
          }
          if (el.style) {
            textStyles[`style-${el.id}`] = Tools.deepClone(el.style) as Record<string, unknown>;
          }
          const rawBlocks = el.metadata?.paragraphBlocks as
            | Array<{ id?: string; text: string; style?: Record<string, unknown> }>
            | undefined;
          textStories[`story-${el.id}`] = {
            id: `story-${el.id}`,
            objectId: el.id,
            text: el.content ?? '',
            blocks: Array.isArray(rawBlocks) && rawBlocks.length > 0
              ? rawBlocks.map((b, idx) => ({
                  id: b.id || `blk-${el.id}-${idx}`,
                  text: b.text,
                  style: b.style ? Tools.deepClone(b.style) : undefined,
                }))
              : [{ id: `blk-${el.id}-0`, text: el.content ?? '' }],
          };
        } else if (el.type === PdfElementType.LIST) {
          const ff = el.style?.fontFamily;
          if (ff) {
            fonts[ff] = { id: ff, family: ff };
          }
          const rawIds = el.metadata?.listItemIds as string[] | undefined;
          textStories[`story-${el.id}`] = {
            id: `story-${el.id}`,
            objectId: el.id,
            text: (el.items ?? []).join('\n'),
            blocks: (el.items ?? []).map((txt, idx) => ({
              id: rawIds?.[idx] || `item-${el.id}-${idx}`,
              text: txt,
              level: el.itemLevels?.[idx] ?? 0,
            })),
          };
        } else if (el.type === PdfElementType.TABLE) {
          const themeId = el.themeId ?? (el.metadata?.themePresetId as string | undefined);
          if (themeId) {
            tableStyles[themeId] = {
              id: themeId,
              ...(el.themeOptions ? { options: Tools.deepClone(el.themeOptions) } : {}),
            };
          }
        } else if (el.type === PdfElementType.IMAGE) {
          const imgKey = el.resourceId || el.id;
          images[imgKey] = {
            id: imgKey,
            src: el.src ?? '',
            resourceId: el.resourceId,
          };
        }
      }

      displayLists[dlId] = {
        id: dlId,
        pageId,
        operations: ops,
      };
    }

    for (const [resId, binding] of Object.entries(snap.resourceBindings ?? {})) {
      if (binding.type === 'font') {
        fonts[resId] = Tools.deepClone(binding) as unknown as Record<string, unknown>;
      } else if (binding.type === 'image') {
        images[resId] = Tools.deepClone(binding) as unknown as Record<string, unknown>;
      }
    }

    const assets: IPdfAssetStore = {
      fonts,
      images,
      ...(baseDoc.assets?.streams ? { streams: Tools.deepClone(baseDoc.assets.streams) } : {}),
    };
    const styles: IPdfStyleStore = {
      text: textStyles,
      table: tableStyles,
    };

    return {
      ...baseDoc,
      objects,
      displayLists,
      textStories,
      assets,
      styles,
      sources: baseDoc.sources ?? (snap.sourceDocumentRef ? { [snap.sourceDocumentRef.id]: Tools.deepClone(snap.sourceDocumentRef) } : {}),
      edits: baseDoc.edits ?? { revision: snap.rev, suppressedSourceIds: [...suppressedSet] },
      exportPlan: baseDoc.exportPlan ?? { strategy: 'hybrid', pageOrder: [...snap.document.pageOrder] },
    };
  }

  /**
   * Compiles and returns a deep-cloned durable `IPdfUnitData` snapshot (matching `pdf.save()`).
   */
  save(): IPdfUnitData {
    return Tools.deepClone(this._snapshot);
  }

  override getRev(): number {
    return this._snapshot.rev;
  }

  override incrementRev(): void {
    this._snapshot.rev += 1;
  }

  override setRev(rev: number): void {
    this._snapshot.rev = rev;
  }

  getPageOrder(): string[] {
    return this._snapshot.document.pageOrder;
  }

  getPage(pageId: string): IPdfPage | undefined {
    return this._snapshot.document.pages[pageId];
  }

  getEffectivePageSize(pageId?: string): IPdfPageSize {
    if (pageId && this._snapshot.document.pages[pageId]?.pageSize) {
      return this._snapshot.document.pages[pageId].pageSize!;
    }
    return this._snapshot.document.pageSize;
  }

  getPageElementsOrdered(pageId: string): IPdfPageElement[] {
    const map = this._snapshot.editState.elementsByPage[pageId] ?? {};
    const order = this._snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    const result: IPdfPageElement[] = [];
    for (const id of order) {
      const el = map[id];
      if (el) {
        result.push(el);
      }
    }
    return result;
  }

  getElement(pageId: string, elementId: string): IPdfPageElement | undefined {
    return this._snapshot.editState.elementsByPage[pageId]?.[elementId];
  }

  getElementsByPage(pageId: string): Record<string, IPdfPageElement> {
    return this._snapshot.editState.elementsByPage[pageId] ?? {};
  }

  getElementOrderByPage(pageId: string): string[] {
    const map = this._snapshot.editState.elementsByPage[pageId] ?? {};
    return [...(this._snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map))];
  }

  getLayers(): IPdfLayer[] {
    return Tools.deepClone(this._snapshot.layers ?? []);
  }

  isElementLocked(el: IPdfPageElement): boolean {
    if (el.locked) return true;
    if (el.layerId && this._snapshot.layers?.length) {
      const layer = this._snapshot.layers.find((l) => l.id === el.layerId);
      if (layer?.locked) return true;
    }
    return false;
  }

  /** Internal synchronous mutators invoked exclusively by IMutation handlers */
  __addElement(pageId: string, element: IPdfPageElement, index?: number): void {
    if (!this._snapshot.editState.elementsByPage[pageId]) {
      this._snapshot.editState.elementsByPage[pageId] = {};
    }
    if (!this._snapshot.editState.elementOrderByPage[pageId]) {
      this._snapshot.editState.elementOrderByPage[pageId] = [];
    }
    this._snapshot.editState.elementsByPage[pageId][element.id] = Tools.deepClone(element);
    const order = this._snapshot.editState.elementOrderByPage[pageId].filter((id) => id !== element.id);
    if (typeof index === 'number' && index >= 0 && index <= order.length) {
      order.splice(index, 0, element.id);
    } else {
      order.push(element.id);
    }
    this._snapshot.editState.elementOrderByPage[pageId] = order;
    this.incrementRev();
    this._notifyChange();
  }

  __updateElements(pageId: string, updates: Array<{ id: string; element: IPdfPageElement }>): void {
    const pageMap = this._snapshot.editState.elementsByPage[pageId];
    if (!pageMap) return;
    for (const item of updates) {
      if (pageMap[item.id]) {
        pageMap[item.id] = Tools.deepClone(item.element);
      }
    }
    this.incrementRev();
    this._notifyChange();
  }

  __removeElements(pageId: string, elementIds: string[]): void {
    const pageMap = this._snapshot.editState.elementsByPage[pageId];
    if (!pageMap) return;
    const idSet = new Set(elementIds);
    for (const id of elementIds) {
      delete pageMap[id];
    }
    const order = this._snapshot.editState.elementOrderByPage[pageId] ?? [];
    this._snapshot.editState.elementOrderByPage[pageId] = order.filter((id) => !idSet.has(id));
    this.incrementRev();
    this._notifyChange();
  }

  __setElementOrder(pageId: string, order: string[]): void {
    this._snapshot.editState.elementOrderByPage[pageId] = [...order];
    this.incrementRev();
    this._notifyChange();
  }

  __addPage(page: IPdfPage, index?: number, elements?: Record<string, IPdfPageElement>, elementOrder?: string[]): void {
    this._snapshot.document.pages[page.id] = Tools.deepClone(page);
    const order = this._snapshot.document.pageOrder.filter((id) => id !== page.id);
    if (typeof index === 'number' && index >= 0 && index <= order.length) {
      order.splice(index, 0, page.id);
    } else {
      order.push(page.id);
    }
    this._snapshot.document.pageOrder = order;
    this._snapshot.editState.elementsByPage[page.id] = elements ? Tools.deepClone(elements) : {};
    this._snapshot.editState.elementOrderByPage[page.id] = elementOrder ? [...elementOrder] : [];
    this.incrementRev();
    this._notifyChange();
  }

  __removePage(pageId: string): void {
    if (this._snapshot.document.pageOrder.length <= 1) return;
    delete this._snapshot.document.pages[pageId];
    this._snapshot.document.pageOrder = this._snapshot.document.pageOrder.filter((id) => id !== pageId);
    delete this._snapshot.editState.elementsByPage[pageId];
    delete this._snapshot.editState.elementOrderByPage[pageId];
    this.incrementRev();
    this._notifyChange();
  }

  __setPageOrder(pageOrder: string[]): void {
    this._snapshot.document.pageOrder = [...pageOrder];
    this.incrementRev();
    this._notifyChange();
  }

  __updatePage(pageId: string, page: IPdfPage): void {
    if (!this._snapshot.document.pages[pageId]) return;
    this._snapshot.document.pages[pageId] = Tools.deepClone(page);
    this.incrementRev();
    this._notifyChange();
  }

  __updateUnitProps(patch: IPdfUnitPropsPatch | undefined | null): boolean {
    if (!patch || typeof patch !== 'object') return false;
    if (patch.name !== undefined) {
      this._snapshot.name = patch.name;
      this._name$.next(patch.name);
    }
    if (patch.pageSize) {
      this._snapshot.document.pageSize = Tools.deepClone(patch.pageSize);
    }
    if (patch.sourceDocumentRef !== undefined) {
      this._snapshot.sourceDocumentRef = patch.sourceDocumentRef
        ? Tools.deepClone(patch.sourceDocumentRef)
        : undefined;
    }
    if (patch.resourceBindings !== undefined) {
      if (patch.replaceResourceBindings) {
        this._snapshot.resourceBindings = Tools.deepClone(patch.resourceBindings);
      } else {
        this._snapshot.resourceBindings = {
          ...(this._snapshot.resourceBindings ?? {}),
          ...Tools.deepClone(patch.resourceBindings),
        };
      }
    }
    if (patch.metadata !== undefined) {
      if (patch.replaceMetadata) {
        this._snapshot.metadata = Tools.deepClone(patch.metadata);
      } else {
        const nextMeta: IPdfUnitMetadata = {
          ...(this._snapshot.metadata ?? {}),
        };
        for (const [key, val] of Object.entries(patch.metadata)) {
          if (val === undefined) {
            delete nextMeta[key];
          } else {
            nextMeta[key] = Tools.deepClone(val);
          }
        }
        this._snapshot.metadata = nextMeta;
      }
    }
    if (patch.document) {
      this._snapshot.document = Tools.deepClone(patch.document);
    }
    if (patch.editState) {
      this._snapshot.editState = Tools.deepClone(patch.editState);
    }
    if (patch.layers !== undefined) {
      this._snapshot.layers = patch.layers ? Tools.deepClone(patch.layers) : undefined;
    }
    if (patch.bookmarks !== undefined) {
      this._snapshot.bookmarks = patch.bookmarks ? Tools.deepClone(patch.bookmarks) : undefined;
      if (!this._snapshot.metadata) {
        this._snapshot.metadata = {};
      }
      if (patch.bookmarks && patch.bookmarks.length > 0) {
        this._snapshot.metadata.bookmarks = Tools.deepClone(patch.bookmarks);
      } else if (patch.bookmarks === null || (Array.isArray(patch.bookmarks) && patch.bookmarks.length === 0)) {
        if (patch.bookmarks === null) {
          delete this._snapshot.metadata.bookmarks;
        } else {
          this._snapshot.metadata.bookmarks = [];
        }
      }
    } else if (patch.metadata !== undefined) {
      if (this._snapshot.metadata?.bookmarks !== undefined) {
        this._snapshot.bookmarks = Tools.deepClone(this._snapshot.metadata.bookmarks);
      } else if (patch.replaceMetadata) {
        delete this._snapshot.bookmarks;
      }
    }
    if (patch.attachments !== undefined) {
      this._snapshot.attachments = patch.attachments ? Tools.deepClone(patch.attachments) : undefined;
    }
    if (patch.security !== undefined) {
      this._snapshot.security = patch.security ? Tools.deepClone(patch.security) : undefined;
    }
    if (patch.securityPermissions !== undefined) {
      this._snapshot.securityPermissions = patch.securityPermissions
        ? Tools.deepClone(patch.securityPermissions)
        : undefined;
    }
    if (patch.signatureEnvelope !== undefined) {
      this._snapshot.signatureEnvelope = patch.signatureEnvelope
        ? Tools.deepClone(patch.signatureEnvelope)
        : undefined;
    }
    if (patch.pdfACompliant !== undefined) {
      if (patch.pdfACompliant === null) delete this._snapshot.pdfACompliant;
      else this._snapshot.pdfACompliant = patch.pdfACompliant;
    }
    if (patch.accessibilityTagged !== undefined) {
      if (patch.accessibilityTagged === null) delete this._snapshot.accessibilityTagged;
      else this._snapshot.accessibilityTagged = patch.accessibilityTagged;
    }
    this.incrementRev();
    this._notifyChange();
    return true;
  }

  private _notifyChange(): void {
    this._snapshotChanged$.next(this._snapshot);
  }
}
