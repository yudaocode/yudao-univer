import {
  generateRandomId,
  type IDocumentBody,
  type Injector,
  IUniverInstanceService,
  type IWorkbookData,
  Tools,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
import { FWorksheet } from '@univerjs/sheets/facade';
import {
  ISheetTemplateService,
  YUDAO_SHEETS_DRAWING_COMMENTS,
} from '@yudaocode/univer-sheets';

export type SheetImageThreadCommentContent = string | IDocumentBody;

export interface IFloatingElementCommentCreateOptions {
  /** Optional caller-supplied stable comment ID. */
  id?: string;
  /** Optional caller-supplied thread ID (defaults to `id`). */
  threadId?: string;
  /** Author user ID (defaults to `'current-user'`). */
  personId?: string;
  /** Alias for `personId`. */
  authorId?: string;
  /** Display-only fallback author name. */
  authorName?: string;
  /** Optional attachment resource IDs. */
  attachments?: string[];
  /** Optional creation timestamp (`Date`, ISO string, or epoch ms). */
  dateTime?: Date | string | number;
}

export interface ISheetDrawingCommentAnchor {
  kind: 'sheet-drawing';
  elementId: string;
  pageId?: string;
}

export interface IFSheetDrawingThreadComment {
  id: string;
  threadId: string;
  ref: string;
  dT: string;
  updateT?: string;
  personId: string;
  authorName?: string;
  text: IDocumentBody;
  attachments?: string[];
  updated?: boolean;
  mentions?: string[];
  parentId?: string;
  resolved?: boolean;
  unitId: string;
  subUnitId: string;
  children?: IFSheetDrawingThreadComment[];
}

export interface IFSheetDrawingThreadCommentInfo {
  unitId: string;
  subUnitId: string;
  threadId: string;
  anchorKind?: 'sheet-drawing' | string | null;
  anchor: ISheetDrawingCommentAnchor | null;
  root: IFSheetDrawingThreadComment;
  children: IFSheetDrawingThreadComment[];
  relativeUserIds: string[];
}

export interface IFSheetImageThreadCommentMixin {
  /**
   * Creates a comment anchored to this over-grid image.
   * @param content Plain text or a Univer document body for rich comment content.
   * @param options Optional stable IDs, author, attachments, and creation time.
   * @returns `true` when the create command succeeds; otherwise, `false`.
   * @throws {TypeError} If the content is empty.
   */
  createCommentAsync(
    content: SheetImageThreadCommentContent,
    options?: IFloatingElementCommentCreateOptions
  ): Promise<boolean>;
  /**
   * Returns locally loaded comments anchored to this image's drawing ID.
   * @returns Matching comment threads in the current worksheet.
   */
  getComments(): IFSheetDrawingThreadCommentInfo[];
  /**
   * Synchronizes known threads and returns comments anchored to this image's drawing ID.
   * @returns A promise resolving to matching synchronized comment threads.
   */
  listCommentsAsync(): Promise<IFSheetDrawingThreadCommentInfo[]>;
}

let cachedThreadCommentModule: {
  ThreadCommentModel?: any;
  ThreadCommentFacadeService?: any;
} | null = null;

void import('@univerjs/thread-comment')
  .then((mod) => {
    cachedThreadCommentModule = mod;
  })
  .catch(() => {
    // Optional @univerjs/thread-comment runtime dependency
  });

function normalizeImageCommentBody(content: SheetImageThreadCommentContent): IDocumentBody {
  if (typeof content === 'string') {
    const trimmed = content.replace(/\r\n$/, '').replace(/\n$/, '').trim();
    if (!trimmed) {
      throw new TypeError('Comment content cannot be empty.');
    }
    const raw = content.replace(/\r\n$/, '').replace(/\n$/, '');
    return {
      dataStream: `${raw}\r\n`,
    };
  }
  if (content && typeof content === 'object' && typeof content.dataStream === 'string') {
    const stripped = content.dataStream.replace(/\r\n$/, '').replace(/\r$/, '').replace(/\n$/, '');
    if (!stripped.trim()) {
      throw new TypeError('Comment content cannot be empty.');
    }
    const cloned = Tools.deepClone(content);
    if (!cloned.dataStream.endsWith('\r\n')) {
      cloned.dataStream = `${stripped}\r\n`;
    }
    return cloned;
  }
  throw new TypeError('Comment content cannot be empty.');
}

function resolveCommentTimestampIso(dateTime?: Date | string | number): string {
  if (dateTime instanceof Date && !Number.isNaN(dateTime.getTime())) {
    return dateTime.toISOString();
  }
  if (typeof dateTime === 'number' && Number.isFinite(dateTime)) {
    return new Date(dateTime).toISOString();
  }
  if (typeof dateTime === 'string' && dateTime.trim()) {
    return dateTime.trim();
  }
  return new Date().toISOString();
}

function resolveImageCommentTarget(instance: any): {
  unitId: string;
  subUnitId: string;
  drawingId: string;
  injector?: Injector;
} | null {
  const drawingId =
    (typeof instance?.getId === 'function' ? instance.getId() : undefined) ??
    instance?._image?.drawingId ??
    instance?.drawingId;
  const unitId =
    (typeof instance?.getUnitId === 'function' ? instance.getUnitId() : undefined) ??
    instance?._image?.unitId ??
    instance?.unitId;
  const subUnitId =
    (typeof instance?.getSubUnitId === 'function' ? instance.getSubUnitId() : undefined) ??
    instance?._image?.subUnitId ??
    instance?.subUnitId ??
    '';
  const injector: Injector | undefined = instance?._injector;
  if (!drawingId || !unitId) {
    return null;
  }
  return {
    unitId: String(unitId),
    subUnitId: String(subUnitId),
    drawingId: String(drawingId),
    injector,
  };
}

function findWorkbookOnInjector(injector: Injector | undefined, unitId: string): Workbook | null {
  if (!injector) return null;
  try {
    if (injector.has(IUniverInstanceService)) {
      return (
        injector
          .get(IUniverInstanceService)
          .getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
      );
    }
  } catch {
    // Ignore when instance service is unavailable
  }
  return null;
}

function readWorkbookResources(workbook: Workbook | null): Array<{ name: string; data: string }> {
  if (!workbook) return [];
  const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
  return internalSnap?.resources ?? workbook.save().resources ?? [];
}

function syncDrawingCommentsToWorkbookSnapshot(
  workbook: Workbook | null,
  drawingComments: Record<string, IFSheetDrawingThreadCommentInfo[]>
): void {
  if (!workbook) return;
  const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
  if (!internalSnap) return;
  internalSnap.resources = Array.isArray(internalSnap.resources) ? internalSnap.resources : [];
  const payload = JSON.stringify(drawingComments);
  const existingIdx = internalSnap.resources.findIndex(
    (r) => r.name === YUDAO_SHEETS_DRAWING_COMMENTS
  );
  if (existingIdx >= 0) {
    internalSnap.resources[existingIdx] = {
      ...internalSnap.resources[existingIdx],
      name: YUDAO_SHEETS_DRAWING_COMMENTS,
      data: payload,
    };
  } else {
    internalSnap.resources.push({
      name: YUDAO_SHEETS_DRAWING_COMMENTS,
      data: payload,
    });
  }
}

const FALLBACK_DRAWING_COMMENTS_BY_UNIT = new Map<
  string,
  Record<string, IFSheetDrawingThreadCommentInfo[]>
>();

function readHydratedDrawingCommentsMap(
  injector: Injector | undefined,
  unitId: string
): Record<string, IFSheetDrawingThreadCommentInfo[]> {
  const wb = findWorkbookOnInjector(injector, unitId);
  let tplSvc: ISheetTemplateService | null = null;
  if (injector) {
    try {
      if (injector.has(ISheetTemplateService)) {
        tplSvc = injector.get(ISheetTemplateService);
      }
    } catch {
      tplSvc = null;
    }
  }

  let mapFromService = tplSvc
    ? (tplSvc.getTemplateMetadata(unitId).drawingComments as
        | Record<string, IFSheetDrawingThreadCommentInfo[]>
        | undefined)
    : FALLBACK_DRAWING_COMMENTS_BY_UNIT.get(unitId);

  const resEntry = readWorkbookResources(wb).find(
    (r) => r.name === YUDAO_SHEETS_DRAWING_COMMENTS
  );
  if (resEntry?.data) {
    try {
      const parsed = JSON.parse(resEntry.data);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        const merged: Record<string, IFSheetDrawingThreadCommentInfo[]> = {
          ...(parsed as Record<string, IFSheetDrawingThreadCommentInfo[]>),
        };
        if (mapFromService) {
          for (const [dId, list] of Object.entries(mapFromService)) {
            if (!Array.isArray(list)) continue;
            const cur = [...(merged[dId] ?? [])];
            const seen = new Set(cur.map((c) => c.threadId || c.root?.id));
            for (const item of list) {
              const key = item.threadId || item.root?.id;
              if (!seen.has(key)) {
                seen.add(key);
                cur.push(item);
              }
            }
            merged[dId] = cur;
          }
        }
        mapFromService = merged;
        if (tplSvc) {
          const prevMeta = tplSvc.getTemplateMetadata(unitId);
          if (!prevMeta.drawingComments) {
            tplSvc.setTemplateMetadata(unitId, {
              ...prevMeta,
              drawingComments: Tools.deepClone(merged),
            });
          }
        } else {
          FALLBACK_DRAWING_COMMENTS_BY_UNIT.set(unitId, Tools.deepClone(merged));
        }
      }
    } catch {
      // Ignore malformed JSON
    }
  }

  return Tools.deepClone(mapFromService ?? {});
}

function writeDrawingCommentsMap(
  injector: Injector | undefined,
  unitId: string,
  nextMap: Record<string, IFSheetDrawingThreadCommentInfo[]>
): void {
  const cloned = Tools.deepClone(nextMap);
  let storedInTpl = false;
  if (injector) {
    try {
      if (injector.has(ISheetTemplateService)) {
        const tplSvc = injector.get(ISheetTemplateService);
        const prevMeta = tplSvc.getTemplateMetadata(unitId);
        tplSvc.setTemplateMetadata(unitId, {
          ...prevMeta,
          drawingComments: cloned,
        });
        storedInTpl = true;
      }
    } catch {
      storedInTpl = false;
    }
  }
  if (!storedInTpl) {
    FALLBACK_DRAWING_COMMENTS_BY_UNIT.set(unitId, cloned);
  }
  const wb = findWorkbookOnInjector(injector, unitId);
  syncDrawingCommentsToWorkbookSnapshot(wb, cloned);
}

function collectNativeThreadCommentModelEntries(
  injector: Injector | undefined,
  unitId: string,
  subUnitId: string,
  drawingId: string
): IFSheetDrawingThreadCommentInfo[] {
  if (!injector || !cachedThreadCommentModule?.ThreadCommentModel) {
    return [];
  }
  try {
    const ModelToken = cachedThreadCommentModule.ThreadCommentModel;
    if (!injector.has(ModelToken)) return [];
    const model = injector.get(ModelToken) as Record<string, any>;
    const unitThreads: any[] = typeof model.getUnit === 'function' ? model.getUnit(unitId) : [];
    const matched: IFSheetDrawingThreadCommentInfo[] = [];
    for (const thread of unitThreads) {
      if (subUnitId && thread.subUnitId && thread.subUnitId !== subUnitId) continue;
      const rawRef = String(thread.root?.ref ?? '');
      let matchesAnchor = false;
      if (rawRef === drawingId) {
        matchesAnchor = true;
      } else if (rawRef.startsWith('{')) {
        try {
          const parsedRef = JSON.parse(rawRef);
          if (parsedRef?.elementId === drawingId) {
            matchesAnchor = true;
          }
        } catch {
          // Ignore non-JSON ref
        }
      }
      if (!matchesAnchor) continue;
      const users =
        thread.relativeUsers instanceof Set
          ? Array.from(thread.relativeUsers).map(String)
          : [String(thread.root?.personId ?? 'current-user')];
      matched.push({
        unitId,
        subUnitId: thread.subUnitId || subUnitId,
        threadId: thread.threadId || thread.root?.threadId || thread.root?.id,
        anchorKind: 'sheet-drawing',
        anchor: {
          kind: 'sheet-drawing',
          elementId: drawingId,
        },
        root: Tools.deepClone(thread.root),
        children: Array.isArray(thread.children) ? Tools.deepClone(thread.children) : [],
        relativeUserIds: users,
      });
    }
    return matched;
  } catch {
    return [];
  }
}

export class FSheetImageThreadCommentMixin
  extends FBase
  implements IFSheetImageThreadCommentMixin
{
  private _commentTarget(): {
    unitId: string;
    subUnitId: string;
    drawingId: string;
    injector?: Injector;
  } | null {
    return resolveImageCommentTarget(this);
  }

  async createCommentAsync(
    content: SheetImageThreadCommentContent,
    options?: IFloatingElementCommentCreateOptions
  ): Promise<boolean> {
    const body = normalizeImageCommentBody(content);
    const target = this._commentTarget();
    if (!target) {
      return false;
    }

    const { unitId, subUnitId, drawingId, injector } = target;
    const commentId = options?.id?.trim() || `img_cmt_${generateRandomId(8)}`;
    const threadId = options?.threadId?.trim() || commentId;
    const personId = options?.personId?.trim() || options?.authorId?.trim() || 'current-user';
    const dT = resolveCommentTimestampIso(options?.dateTime);
    const anchor: ISheetDrawingCommentAnchor = {
      kind: 'sheet-drawing',
      elementId: drawingId,
    };
    const ref = JSON.stringify(anchor);

    const rootComment: IFSheetDrawingThreadComment = {
      id: commentId,
      threadId,
      ref,
      dT,
      personId,
      ...(options?.authorName ? { authorName: options.authorName } : {}),
      text: body,
      ...(options?.attachments ? { attachments: [...options.attachments] } : {}),
      resolved: false,
      unitId,
      subUnitId,
    };

    const threadInfo: IFSheetDrawingThreadCommentInfo = {
      unitId,
      subUnitId,
      threadId,
      anchorKind: 'sheet-drawing',
      anchor,
      root: rootComment,
      children: [],
      relativeUserIds: [personId],
    };

    const allMap = readHydratedDrawingCommentsMap(injector, unitId);
    const existing = [...(allMap[drawingId] ?? [])];
    const dupIdx = existing.findIndex(
      (c) => c.threadId === threadId || c.root?.id === commentId
    );
    if (dupIdx >= 0) {
      existing[dupIdx] = threadInfo;
    } else {
      existing.push(threadInfo);
    }
    allMap[drawingId] = existing;
    writeDrawingCommentsMap(injector, unitId, allMap);

    // Also synchronize into ThreadCommentModel if @univerjs/thread-comment is active on this injector
    if (injector && cachedThreadCommentModule?.ThreadCommentModel) {
      try {
        const ModelToken = cachedThreadCommentModule.ThreadCommentModel;
        if (injector.has(ModelToken)) {
          const model = injector.get(ModelToken) as Record<string, any>;
          if (typeof model.getComment === 'function' && !model.getComment(unitId, subUnitId, commentId)) {
            model.addComment?.(unitId, subUnitId, Tools.deepClone(rootComment));
          }
        }
      } catch {
        // Optional sync with ThreadCommentModel
      }
    }

    return true;
  }

  getComments(): IFSheetDrawingThreadCommentInfo[] {
    const target = this._commentTarget();
    if (!target) {
      return [];
    }
    const { unitId, subUnitId, drawingId, injector } = target;
    const allMap = readHydratedDrawingCommentsMap(injector, unitId);
    const stored = (allMap[drawingId] ?? [])
      .filter((entry) => !subUnitId || !entry.subUnitId || entry.subUnitId === subUnitId)
      .map((entry) => {
        const cloned = Tools.deepClone(entry);
        cloned.unitId = unitId;
        if (subUnitId) cloned.subUnitId = subUnitId;
        if (cloned.root) {
          cloned.root.unitId = unitId;
          if (subUnitId) cloned.root.subUnitId = subUnitId;
        }
        cloned.anchorKind = cloned.anchorKind ?? 'sheet-drawing';
        cloned.anchor = cloned.anchor ?? { kind: 'sheet-drawing', elementId: drawingId };
        return cloned;
      });

    const nativeEntries = collectNativeThreadCommentModelEntries(
      injector,
      unitId,
      subUnitId,
      drawingId
    );
    if (nativeEntries.length > 0) {
      const seen = new Set(stored.map((c) => c.threadId || c.root?.id));
      for (const n of nativeEntries) {
        const key = n.threadId || n.root?.id;
        if (!seen.has(key)) {
          seen.add(key);
          stored.push(n);
        }
      }
    }

    return stored;
  }

  async listCommentsAsync(): Promise<IFSheetDrawingThreadCommentInfo[]> {
    return this.getComments();
  }
}

const PATCHED_IMAGE_CLASSES = new WeakSet<object>();

export function extendOverGridImageWithThreadComments(targetClass: any): boolean {
  if (!targetClass || (typeof targetClass !== 'function' && typeof targetClass !== 'object')) {
    return false;
  }
  if (PATCHED_IMAGE_CLASSES.has(targetClass)) {
    return true;
  }
  PATCHED_IMAGE_CLASSES.add(targetClass);

  if (typeof targetClass.extend === 'function') {
    targetClass.extend(FSheetImageThreadCommentMixin);
    return true;
  }

  const proto = targetClass.prototype ?? targetClass;
  if (!proto || typeof proto !== 'object') {
    return false;
  }
  for (const methodName of [
    '_commentTarget',
    'createCommentAsync',
    'getComments',
    'listCommentsAsync',
  ] as const) {
    const desc = Object.getOwnPropertyDescriptor(
      FSheetImageThreadCommentMixin.prototype,
      methodName
    );
    if (desc && !Object.prototype.hasOwnProperty.call(proto, methodName)) {
      Object.defineProperty(proto, methodName, desc);
    }
  }
  return true;
}

function ensureImageInstancePatched(img: any): any {
  if (img && typeof img === 'object') {
    const ctor = Object.getPrototypeOf(img)?.constructor;
    if (ctor && ctor !== Object) {
      extendOverGridImageWithThreadComments(ctor);
    } else {
      extendOverGridImageWithThreadComments(Object.getPrototypeOf(img));
    }
  }
  return img;
}

const WRAPPED_PROTO_FN_FLAG = Symbol.for('yudao.sheets.imageThreadCommentWrapped');

function wrapWorksheetDrawingImageGetters(): void {
  const wsProto = FWorksheet.prototype as Record<string, any>;
  if (typeof wsProto.getImages === 'function' && !wsProto.getImages[WRAPPED_PROTO_FN_FLAG]) {
    const origGetImages = wsProto.getImages;
    const wrappedGetImages = function (this: unknown, ...args: unknown[]) {
      const list = origGetImages.apply(this, args);
      if (Array.isArray(list)) {
        for (const item of list) {
          ensureImageInstancePatched(item);
        }
      }
      return list;
    };
    (wrappedGetImages as any)[WRAPPED_PROTO_FN_FLAG] = true;
    wsProto.getImages = wrappedGetImages;
  }

  if (typeof wsProto.getImageById === 'function' && !wsProto.getImageById[WRAPPED_PROTO_FN_FLAG]) {
    const origGetImageById = wsProto.getImageById;
    const wrappedGetImageById = function (this: unknown, ...args: unknown[]) {
      const item = origGetImageById.apply(this, args);
      return ensureImageInstancePatched(item);
    };
    (wrappedGetImageById as any)[WRAPPED_PROTO_FN_FLAG] = true;
    wsProto.getImageById = wrappedGetImageById;
  }
}

function wrapUniverDrawingFactory(): void {
  const uProto = FUniver.prototype as Record<string, any>;
  if (
    typeof uProto._createFOverGridImage === 'function' &&
    !uProto._createFOverGridImage[WRAPPED_PROTO_FN_FLAG]
  ) {
    const origFactory = uProto._createFOverGridImage;
    const wrappedFactory = function (this: unknown, ...args: unknown[]) {
      const item = origFactory.apply(this, args);
      return ensureImageInstancePatched(item);
    };
    (wrappedFactory as any)[WRAPPED_PROTO_FN_FLAG] = true;
    uProto._createFOverGridImage = wrappedFactory;
  }
}

function installOverGridImageAutoExtensionHooks(): void {
  // 1. Wrap already-registered @univerjs/sheets-drawing/facade methods if loaded beforehand
  wrapWorksheetDrawingImageGetters();
  wrapUniverDrawingFactory();

  // 2. Hook FWorksheet.extend & FUniver.extend so loading @univerjs/sheets-drawing/facade afterwards also auto-wraps
  const wsStatic = FWorksheet as unknown as Record<string, any>;
  if (typeof wsStatic.extend === 'function' && !wsStatic.extend[WRAPPED_PROTO_FN_FLAG]) {
    const origWsExtend = wsStatic.extend.bind(FWorksheet);
    const wrappedWsExtend = (source: unknown) => {
      const res = origWsExtend(source);
      wrapWorksheetDrawingImageGetters();
      return res;
    };
    (wrappedWsExtend as any)[WRAPPED_PROTO_FN_FLAG] = true;
    wsStatic.extend = wrappedWsExtend;
  }

  const uStatic = FUniver as unknown as Record<string, any>;
  if (typeof uStatic.extend === 'function' && !uStatic.extend[WRAPPED_PROTO_FN_FLAG]) {
    const origUExtend = uStatic.extend.bind(FUniver);
    const wrappedUExtend = (source: unknown) => {
      const res = origUExtend(source);
      wrapUniverDrawingFactory();
      return res;
    };
    (wrappedUExtend as any)[WRAPPED_PROTO_FN_FLAG] = true;
    uStatic.extend = wrappedUExtend;
  }

  // 3. Eagerly extend FOverGridImage.prototype via optional dynamic import when @univerjs/sheets-drawing is installed
  void import('@univerjs/sheets-drawing/facade')
    .then((mod) => {
      if (mod?.FOverGridImage) {
        extendOverGridImageWithThreadComments(mod.FOverGridImage);
      }
      wrapWorksheetDrawingImageGetters();
      wrapUniverDrawingFactory();
    })
    .catch(() => {
      // Optional peer dependency @univerjs/sheets-drawing is not installed
    });
}

installOverGridImageAutoExtensionHooks();

declare module '@univerjs/sheets-drawing/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FOverGridImage extends IFSheetImageThreadCommentMixin {}
}
