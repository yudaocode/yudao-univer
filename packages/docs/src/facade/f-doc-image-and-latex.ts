import {
  CustomRangeType,
  DataStreamTreeTokenType,
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type IDocumentBody,
  type IDocumentData,
  ImageSourceType,
  type Injector,
  type IObjectPositionH,
  type IObjectPositionV,
  type ISize,
  IUniverInstanceService,
  ObjectRelativeFromH,
  ObjectRelativeFromV,
  PositionedObjectLayoutType,
  RichTextBuilder,
  RichTextValue,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import { DocSelectionManagerService } from '@univerjs/docs';
import { FDocument } from '@univerjs/docs/facade';
import {
  AddDocCommentCommand,
  ensureDocsExtCoreBootstrapped,
  type IDocCommentThread,
  listDocCommentsFromSnapshot,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  listLiveSmartArts,
  removeInlineDrawingBlockFromBody,
  spliceDocumentBodySpan,
} from '@yudaocode/univer-docs';
import type { IFacadeThreadCommentInfo } from './f-doc-blocks';
import {
  commitFacadeSnapshotMutation,
  readJsonResourceMap,
  stripStructuralControlChars,
  writeJsonResourceMap,
} from './f-doc-model-helpers';
import { isDocObjectLockedForEdit } from './f-doc-permission';

const ELEMENT_COMMENTS_RESOURCE = 'DOCS_ELEMENT_COMMENTS_PLUGIN';

// ============================================================================
// 1. RichTextBuilder.prototype.latex() (1.6.3 Facade Mixin)
// ============================================================================

/**
 * Options for an inline LaTeX formula embedded in a rich-text value.
 */
export interface IRichTextLatexOptions {
  /** Stable custom-range id. Agents may omit this unless they need to identify the formula later. */
  rangeId?: string;
}

/**
 * LaTeX methods mixed into `RichTextBuilder`.
 */
export interface IRichTextLatexMixin {
  /**
   * Appends one self-contained inline LaTeX formula.
   *
   * @param latex LaTeX source without delimiters.
   * @param options Optional stable formula range id.
   * @returns The current builder for chaining.
   */
  latex(latex: string, options?: IRichTextLatexOptions): RichTextBuilder;
}

RichTextBuilder.prototype.latex = function (
  this: RichTextBuilder,
  latex: string,
  options?: IRichTextLatexOptions
): RichTextBuilder {
  const normalized = String(latex ?? '').trim();
  if (!normalized) {
    return this;
  }
  const rangeId = options?.rangeId?.trim() || `latex_${generateRandomId(8)}`;
  const fragment = RichTextValue.createByBody({
    dataStream: normalized,
    textRuns: [
      {
        st: 0,
        ed: normalized.length,
        ts: {
          ff: 'Cambria Math, Times New Roman, serif',
          it: 1,
        },
      },
    ],
    customRanges: [
      {
        rangeId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: 0,
        endIndex: normalized.length - 1,
        wholeEntity: true,
        properties: {
          latex: normalized,
          kind: 'inline',
          displayMode: false,
          yudaoBlockKind: 'latexFormula',
          inlineRichTextLatex: true,
          blockId: rangeId,
          spec: {
            id: rangeId,
            latex: normalized,
            displayMode: false,
          },
        },
      },
    ],
  });
  this.insertRichText(fragment);
  return this;
};

if (typeof (RichTextBuilder.prototype as unknown as { build?: unknown }).build !== 'function') {
  (RichTextBuilder.prototype as unknown as { build: () => RichTextValue }).build = function (
    this: RichTextBuilder
  ): RichTextValue {
    return RichTextValue.create(Tools.deepClone(this.getData()));
  };
}

declare module '@univerjs/core' {
  // eslint-disable-next-line ts/naming-convention
  interface RichTextBuilder extends IRichTextLatexMixin {
    /** Builds a detached `RichTextValue` snapshot from this builder. */
    build(): RichTextValue;
  }
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface RichTextBuilder extends IRichTextLatexMixin {
    /** Builds a detached `RichTextValue` snapshot from this builder. */
    build(): RichTextValue;
  }
}

// ============================================================================
// 2. Docs Image Thread Comments (1.6.3 Facade Mixin)
// ============================================================================

/** Plain text or a Univer document body used as comment content. */
export type ThreadCommentContent = string | IDocumentBody;

export interface IFloatingElementCommentCreateOptions {
  /** Caller-supplied stable comment ID, useful for idempotent agent workflows. */
  id?: string;
  /** Caller-supplied thread ID. Defaults to the root comment ID. */
  threadId?: string;
  /** Author user ID. */
  personId?: string;
  /** Display-only author name. */
  authorName?: string;
  /** Compatibility alias for author display name. */
  author?: string;
  /** Attachment resource IDs. */
  attachments?: string[];
  /** Creation time (`Date` or ISO timestamp). */
  dateTime?: Date | string;
  /** Compatibility alias for creation time. */
  createdAt?: string;
}

export interface IFDocumentInsertImageOptions {
  /** The image source. */
  source: string;
  /** The image source type (`URL`, `BASE64`, `UUID`). Defaults to inferred from `source`. */
  imageSourceType?: ImageSourceType | string;
  /** The width in pixels. */
  width?: number;
  /** The height in pixels. */
  height?: number;
  /** The clockwise rotation angle in degrees. Defaults to `0`. */
  angle?: number;
  /** The horizontal position relative to the document. */
  positionH?: IObjectPositionH;
  /** The vertical position relative to the document. */
  positionV?: IObjectPositionV;
  /** The image wrapping style. Defaults to `INLINE`. */
  wrappingStyle?: PositionedObjectLayoutType | number | string;
  /** The document range at which to insert the image. */
  textRange?: {
    startOffset: number;
    endOffset?: number;
    collapsed?: boolean;
    segmentId?: string;
  };
  /** Optional stable drawing ID. */
  drawingId?: string;
  /** Optional title / alt text. */
  title?: string;
  /** Optional description. */
  description?: string;
}

export interface IFDocumentImageThreadCommentMixin {
  /**
   * Creates a comment anchored to this document image.
   * @param content Plain text or a Univer document body for rich comment content.
   * @param options Optional stable IDs, author, attachments, and creation time.
   * @returns `true` when the create command succeeds; otherwise, `false`.
   * @throws {TypeError} If the content is empty.
   */
  createCommentAsync(
    content: ThreadCommentContent,
    options?: IFloatingElementCommentCreateOptions
  ): Promise<boolean>;
  /**
   * Returns locally loaded comments anchored to this image's drawing ID.
   */
  getComments(): IFacadeThreadCommentInfo[];
  /**
   * Synchronizes known threads and returns comments anchored to this image's drawing ID.
   */
  listCommentsAsync(): Promise<IFacadeThreadCommentInfo[]>;
}

function extractCommentBodyAndText(content: unknown): {
  text: string;
  body: IDocumentBody;
} {
  if (typeof content === 'string') {
    const trimmed = content.trim();
    if (!trimmed) {
      throw new TypeError('Document image comment content must not be empty.');
    }
    return {
      text: trimmed,
      body: {
        dataStream: `${trimmed}\r\n`,
        paragraphs: [{ startIndex: trimmed.length, paragraphId: `p_${generateRandomId(6)}` }],
      },
    };
  }

  if (content && typeof content === 'object') {
    const maybeRichText = content as { getData?: () => IDocumentData };
    const docBody: IDocumentBody | undefined =
      typeof maybeRichText.getData === 'function'
        ? maybeRichText.getData().body
        : (content as IDocumentBody);
    if (docBody && typeof docBody.dataStream === 'string') {
      const plain = stripStructuralControlChars(docBody.dataStream).trim();
      if (!plain) {
        throw new TypeError('Document image comment content must not be empty.');
      }
      const hasTerminator = docBody.dataStream.endsWith('\r\n');
      const normalizedBody: IDocumentBody = hasTerminator
        ? Tools.deepClone(docBody)
        : {
            ...Tools.deepClone(docBody),
            dataStream: `${docBody.dataStream}\r\n`,
            paragraphs: docBody.paragraphs?.length
              ? Tools.deepClone(docBody.paragraphs)
              : [{ startIndex: docBody.dataStream.length, paragraphId: `p_${generateRandomId(6)}` }],
          };
      return {
        text: plain,
        body: normalizedBody,
      };
    }
  }

  throw new TypeError('Document image comment content must not be empty.');
}

function resolveDocServicesFromImageInstance(instance: {
  getUnitId: () => string;
  _injector?: Injector;
  _document?: FDocument;
}): {
  docModel: DocumentDataModel | null;
  commandService: ICommandService | null;
  injector: Injector | undefined;
} {
  const unitId = instance.getUnitId();
  const injector =
    instance._injector ??
    ((instance._document as unknown as { _injector?: Injector } | undefined)?._injector);

  let docModel: DocumentDataModel | null = null;
  if (instance._document && typeof instance._document.getDocumentDataModel === 'function') {
    docModel = instance._document.getDocumentDataModel();
  } else if (injector?.has(IUniverInstanceService)) {
    docModel =
      injector
        .get(IUniverInstanceService)
        .getUnit<DocumentDataModel>(unitId, UniverInstanceType.UNIVER_DOC) ?? null;
  }

  const commandService =
    injector && injector.has(ICommandService) ? injector.get(ICommandService) : null;
  if (injector) {
    ensureDocsExtCoreBootstrapped(injector);
  }
  return { docModel, commandService, injector };
}

function isNonImageDrawingBlock(snapshot: IDocumentData, drawingId: string): boolean {
  for (const r of snapshot.body?.customRanges ?? []) {
    const props = r.properties as Record<string, unknown> | undefined;
    if (props?.blockId === drawingId) {
      const kind = String(props.yudaoBlockKind ?? '');
      if (
        kind === 'docChart' ||
        kind === 'docShape' ||
        kind === 'latexFormula' ||
        kind === 'smartArt' ||
        kind === 'medicalFormula' ||
        kind === 'barcodeBlock'
      ) {
        return true;
      }
    }
  }
  if (listLiveDocCharts(snapshot).some((c) => c.id === drawingId)) return true;
  if (listLiveDocShapes(snapshot).some((s) => s.id === drawingId)) return true;
  if (listLiveLatexFormulas(snapshot).some((l) => l.id === drawingId)) return true;
  if (listLiveSmartArts(snapshot).some((s) => s.id === drawingId)) return true;
  return false;
}

/**
 * Facade API for an image drawing in a document.
 */
export class FDocumentImage extends FBase {
  protected readonly _document: FDocument;
  protected readonly _imageId: string;
  protected readonly _injector: Injector;

  constructor(document: FDocument, imageId: string, injector: Injector) {
    super();
    this._document = document;
    this._imageId = imageId;
    this._injector = injector;
  }

  private _getDocModel(): DocumentDataModel {
    return this._document.getDocumentDataModel();
  }

  private _getCommandService(): ICommandService {
    return this._injector.get(ICommandService);
  }

  private _getRawDrawing(): Record<string, any> | undefined {
    const drawings = this._getDocModel().getSnapshot().drawings as Record<string, any> | undefined;
    return drawings?.[this._imageId];
  }

  getUnitId(): string {
    return this._document.getId();
  }

  getId(): string {
    return this._imageId;
  }

  getDrawingId(): string {
    return this._imageId;
  }

  getSource(): string | undefined {
    return this._getRawDrawing()?.source;
  }

  getSourceType(): ImageSourceType | undefined {
    return this._getRawDrawing()?.imageSourceType;
  }

  getSize(): ISize | null {
    const drw = this._getRawDrawing();
    if (!drw) return null;
    const size = drw.docTransform?.size ?? drw.transform;
    if (!size) return null;
    return {
      width: Number(size.width ?? 0),
      height: Number(size.height ?? 0),
    };
  }

  getAngle(): number | undefined {
    const drw = this._getRawDrawing();
    if (!drw) return undefined;
    return Number(drw.docTransform?.angle ?? drw.transform?.angle ?? 0);
  }

  getPositionH(): IObjectPositionH | null {
    const drw = this._getRawDrawing();
    if (!drw) return null;
    return drw.docTransform?.positionH
      ? Tools.deepClone(drw.docTransform.positionH)
      : { relativeFrom: ObjectRelativeFromH.PAGE, posOffset: 0 };
  }

  getPositionV(): IObjectPositionV | null {
    const drw = this._getRawDrawing();
    if (!drw) return null;
    return drw.docTransform?.positionV
      ? Tools.deepClone(drw.docTransform.positionV)
      : { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 };
  }

  getImageData(): Record<string, any> | null {
    const drw = this._getRawDrawing();
    return drw ? Tools.deepClone(drw) : null;
  }

  setSize(width: number, height: number): boolean {
    if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
      return false;
    }
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        size: { width, height },
      };
      drw.transform = { ...(drw.transform ?? {}), width, height };
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  setRotate(angle: number): boolean {
    if (!Number.isFinite(angle)) return false;
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      drw.docTransform = { ...(drw.docTransform ?? {}), angle };
      drw.transform = { ...(drw.transform ?? {}), angle };
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  setPositionH(positionH: IObjectPositionH): boolean {
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        positionH: Tools.deepClone(positionH),
      };
      drw.transform = {
        ...(drw.transform ?? {}),
        left: positionH.posOffset ?? 0,
      };
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  setPositionV(positionV: IObjectPositionV): boolean {
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        positionV: Tools.deepClone(positionV),
      };
      drw.transform = {
        ...(drw.transform ?? {}),
        top: positionV.posOffset ?? 0,
      };
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  setWrappingStyle(wrappingStyle: PositionedObjectLayoutType | number | string): boolean {
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      drw.layoutType = wrappingStyle;
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  private _arrangeOrder(mode: 'forward' | 'backward' | 'back' | 'front'): boolean {
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drw = (snap.drawings as Record<string, any> | undefined)?.[this._imageId];
      if (!drw) return null;
      const order = [...(snap.drawingsOrder ?? Object.keys(snap.drawings ?? {}))];
      const idx = order.indexOf(this._imageId);
      if (idx >= 0) {
        order.splice(idx, 1);
      }
      if (mode === 'front') order.push(this._imageId);
      else if (mode === 'back') order.unshift(this._imageId);
      else if (mode === 'forward') order.splice(Math.min(order.length, Math.max(0, idx) + 1), 0, this._imageId);
      else order.splice(Math.max(0, idx - 1), 0, this._imageId);
      snap.drawingsOrder = order;
      return { snapshot: snap, result: true };
    });
    return ok;
  }

  setForward(): boolean {
    return this._arrangeOrder('forward');
  }

  setBackward(): boolean {
    return this._arrangeOrder('backward');
  }

  setBack(): boolean {
    return this._arrangeOrder('back');
  }

  setFront(): boolean {
    return this._arrangeOrder('front');
  }

  remove(): boolean {
    const docModel = this._getDocModel();
    const cmdSvc = this._getCommandService();
    if (isDocObjectLockedForEdit(docModel, cmdSvc, this._injector, this._imageId)) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, this._injector, (snap) => {
      const drawings = snap.drawings as Record<string, any> | undefined;
      if (!drawings?.[this._imageId]) return null;
      if (snap.body) {
        const nextBody = removeInlineDrawingBlockFromBody(snap.body, this._imageId);
        if (nextBody) {
          snap.body = nextBody;
        }
      }
      delete drawings[this._imageId];
      snap.drawingsOrder = (snap.drawingsOrder ?? []).filter((id) => id !== this._imageId);
      return { snapshot: snap, result: true };
    });
    return ok;
  }
}

export interface FDocumentImage extends IFDocumentImageThreadCommentMixin {}

export const FDocDrawing = FDocumentImage;
export type FDocDrawing = FDocumentImage;

export class FDocumentImageThreadCommentMixin
  extends FDocumentImage
  implements IFDocumentImageThreadCommentMixin
{
  async createCommentAsync(
    content: ThreadCommentContent,
    options?: IFloatingElementCommentCreateOptions
  ): Promise<boolean> {
    const { text, body } = extractCommentBodyAndText(content);
    const drawingId = this.getId();
    const unitId = this.getUnitId();
    const { docModel, commandService, injector } = resolveDocServicesFromImageInstance(
      this as unknown as { getUnitId: () => string; _injector?: Injector; _document?: FDocument }
    );
    if (!docModel || !commandService) {
      return false;
    }
    if (isDocObjectLockedForEdit(docModel, commandService, injector, drawingId)) {
      return false;
    }
    const currentSnap = docModel.getSnapshot();
    const drawings = currentSnap.drawings as Record<string, unknown> | undefined;
    if (!drawings || !drawings[drawingId]) {
      return false;
    }

    const commentId = options?.id?.trim() || `cmt_img_${generateRandomId(6)}`;
    const threadId = options?.threadId?.trim() || commentId;
    const personId = options?.personId?.trim() || 'default-user';
    const authorName =
      options?.authorName?.trim() || options?.author?.trim() || options?.personId?.trim() || 'Reviewer';
    const isoTime =
      options?.dateTime instanceof Date
        ? options.dateTime.toISOString()
        : typeof options?.dateTime === 'string' && options.dateTime.trim()
          ? options.dateTime.trim()
          : options?.createdAt?.trim() || new Date().toISOString();
    const attachments = options?.attachments ? [...options.attachments] : undefined;

    const entry: IFacadeThreadCommentInfo = {
      id: commentId,
      threadId,
      unitId,
      subUnitId: unitId,
      drawingId,
      text,
      body: Tools.deepClone(body),
      author: authorName,
      personId,
      dT: isoTime,
      createdAt: isoTime,
      resolved: false,
      ...(attachments ? { attachments } : {}),
      anchorKind: 'doc-drawing',
      anchor: {
        kind: 'doc-drawing',
        elementId: drawingId,
      },
      relativeUserIds: [personId],
    };

    const { ok } = commitFacadeSnapshotMutation(docModel, commandService, injector, (snap) => {
      const map = readJsonResourceMap<IFacadeThreadCommentInfo[]>(snap, ELEMENT_COMMENTS_RESOURCE);
      const list = [...(map[drawingId] ?? [])];
      const existingIdx = list.findIndex((item) => item.id === commentId);
      if (existingIdx >= 0) {
        list[existingIdx] = entry;
      } else {
        list.push(entry);
      }
      map[drawingId] = list;
      writeJsonResourceMap(snap, ELEMENT_COMMENTS_RESOURCE, map);
      return { snapshot: snap, result: true };
    });

    const blk = docModel.getSnapshot().body?.customBlocks?.find((b) => b.blockId === drawingId);
    if (blk) {
      commandService.syncExecuteCommand(AddDocCommentCommand.id, {
        unitId,
        spec: {
          id: commentId,
          content: text,
          author: authorName,
          startOffset: blk.startIndex,
          endOffset: blk.startIndex + 1,
        },
      });
    }

    return ok;
  }

  getComments(): IFacadeThreadCommentInfo[] {
    const drawingId = this.getId();
    const unitId = this.getUnitId();
    const { docModel } = resolveDocServicesFromImageInstance(
      this as unknown as { getUnitId: () => string; _injector?: Injector; _document?: FDocument }
    );
    if (!docModel) return [];
    const snap = docModel.getSnapshot();
    const drawings = snap.drawings as Record<string, unknown> | undefined;
    if (!drawings || !drawings[drawingId]) {
      return [];
    }

    const map = readJsonResourceMap<IFacadeThreadCommentInfo[]>(snap, ELEMENT_COMMENTS_RESOURCE);
    if (map[drawingId]?.length) {
      return Tools.deepClone(map[drawingId]!).map((item) => ({
        ...item,
        unitId: item.unitId ?? unitId,
        subUnitId: item.subUnitId ?? unitId,
        drawingId: item.drawingId ?? drawingId,
        anchorKind: item.anchorKind ?? 'doc-drawing',
        anchor: item.anchor ?? { kind: 'doc-drawing', elementId: drawingId },
        relativeUserIds: item.relativeUserIds ?? (item.personId ? [item.personId] : []),
      }));
    }

    const blk = snap.body?.customBlocks?.find((b) => b.blockId === drawingId);
    if (!blk) return [];
    return listDocCommentsFromSnapshot(snap)
      .filter((c: IDocCommentThread) => c.startIndex === blk.startIndex)
      .map((c: IDocCommentThread) => ({
        id: c.id,
        threadId: c.id,
        unitId,
        subUnitId: unitId,
        drawingId,
        text: c.content,
        author: c.author,
        dT: c.createdAt,
        createdAt: c.createdAt,
        resolved: c.resolved,
        anchorKind: 'doc-drawing',
        anchor: { kind: 'doc-drawing', elementId: drawingId },
        relativeUserIds: c.author ? [c.author] : [],
      }));
  }

  async listCommentsAsync(): Promise<IFacadeThreadCommentInfo[]> {
    return this.getComments();
  }
}

FDocumentImage.extend(FDocumentImageThreadCommentMixin);

// Ensure any native `FDocumentImage` instance returned by `@univerjs/docs-drawing/facade`
// also receives `createCommentAsync`, `getComments`, and `listCommentsAsync` on its prototype.
function ensureImageThreadCommentMethodsInstalled<T>(img: T): T {
  if (!img || typeof img !== 'object') return img;
  const proto = Object.getPrototypeOf(img);
  if (proto && typeof proto.createCommentAsync !== 'function') {
    for (const methodName of ['createCommentAsync', 'getComments', 'listCommentsAsync'] as const) {
      const desc = Object.getOwnPropertyDescriptor(
        FDocumentImageThreadCommentMixin.prototype,
        methodName
      );
      if (desc) {
        Object.defineProperty(proto, methodName, {
          ...desc,
          configurable: true,
          writable: true,
        });
      }
    }
  }
  return img;
}

export interface IFDocumentImageFacadeMixin {
  insertImage(options: IFDocumentInsertImageOptions): Promise<FDocumentImage | null>;
  getImage(imageId: string): FDocumentImage | null;
  getImages(): FDocumentImage[];
}

function standaloneInsertImage(
  doc: FDocument,
  options: IFDocumentInsertImageOptions
): Promise<FDocumentImage | null> {
  if (!options || typeof options.source !== 'string' || !options.source.trim()) {
    return Promise.resolve(null);
  }
  const injector = (doc as unknown as { _injector: Injector })._injector;
  ensureDocsExtCoreBootstrapped(injector);
  const docModel = doc.getDocumentDataModel();
  const cmdSvc = injector.get(ICommandService);
  const unitId = docModel.getUnitId();

  if (isDocObjectLockedForEdit(docModel, cmdSvc, injector, unitId)) {
    return Promise.resolve(null);
  }

  const imageId = options.drawingId?.trim() || `doc_img_${generateRandomId(6)}`;
  const width = Number.isFinite(options.width) && (options.width ?? 0) > 0 ? Number(options.width) : 240;
  const height = Number.isFinite(options.height) && (options.height ?? 0) > 0 ? Number(options.height) : 160;
  const angle = Number.isFinite(options.angle) ? Number(options.angle) : 0;
  const sourceType =
    options.imageSourceType ??
    (options.source.startsWith('data:') ? ImageSourceType.BASE64 : ImageSourceType.URL);
  const layoutType = options.wrappingStyle ?? PositionedObjectLayoutType.INLINE;
  const positionH: IObjectPositionH = options.positionH ?? {
    relativeFrom: ObjectRelativeFromH.PAGE,
    posOffset: 0,
  };
  const positionV: IObjectPositionV = options.positionV ?? {
    relativeFrom: ObjectRelativeFromV.PARAGRAPH,
    posOffset: 0,
  };

  const { ok } = commitFacadeSnapshotMutation(docModel, cmdSvc, injector, (snap) => {
    const body = snap.body;
    if (!body) return null;

    let insertOffset = options.textRange?.startOffset;
    let deleteEnd = options.textRange?.endOffset;
    if (insertOffset === undefined) {
      try {
        if (injector.has(DocSelectionManagerService)) {
          const activeRange = injector.get(DocSelectionManagerService).getActiveTextRange();
          if (activeRange) {
            insertOffset = activeRange.startOffset;
            deleteEnd = activeRange.endOffset;
          }
        }
      } catch {
        // Headless fallback
      }
    }

    const maxInsertOffset = Math.max(0, body.dataStream.length - 2);
    const clampedStart = Math.max(0, Math.min(insertOffset ?? maxInsertOffset, maxInsertOffset));
    const clampedEndExclusive = Math.max(
      clampedStart,
      Math.min(deleteEnd ?? clampedStart, maxInsertOffset)
    );

    const nextBody =
      clampedEndExclusive > clampedStart
        ? spliceDocumentBodySpan(
            body,
            clampedStart,
            clampedEndExclusive - 1,
            DataStreamTreeTokenType.CUSTOM_BLOCK
          )
        : spliceDocumentBodySpan(
            body,
            clampedStart,
            clampedStart - 1,
            DataStreamTreeTokenType.CUSTOM_BLOCK
          );

    const existingBlocks = [...(nextBody.customBlocks ?? [])];
    existingBlocks.push({
      startIndex: clampedStart,
      blockId: imageId,
      blockType: 0,
    });
    existingBlocks.sort((a, b) => a.startIndex - b.startIndex);
    nextBody.customBlocks = existingBlocks;
    snap.body = nextBody;

    const drawings = ((snap.drawings ?? {}) as Record<string, any>);
    drawings[imageId] = {
      unitId,
      subUnitId: unitId,
      drawingId: imageId,
      drawingType: 0,
      imageSourceType: sourceType,
      source: options.source,
      title: options.title ?? '',
      description: options.description ?? '',
      layoutType,
      behindDoc: 0,
      wrapText: 0,
      distT: 0,
      distB: 0,
      distL: 0,
      distR: 0,
      transform: {
        width,
        height,
        left: positionH.posOffset ?? 0,
        top: positionV.posOffset ?? 0,
        angle,
      },
      docTransform: {
        size: { width, height },
        positionH: Tools.deepClone(positionH),
        positionV: Tools.deepClone(positionV),
        angle,
      },
    };
    snap.drawings = drawings as any;
    const order = [...(snap.drawingsOrder ?? [])];
    if (!order.includes(imageId)) {
      order.push(imageId);
    }
    snap.drawingsOrder = order;
    return { snapshot: snap, result: true };
  });

  if (!ok) {
    return Promise.resolve(null);
  }
  return Promise.resolve(new FDocumentImage(doc, imageId, injector));
}

function standaloneGetImage(doc: FDocument, imageId: string): FDocumentImage | null {
  if (!imageId) return null;
  const injector = (doc as unknown as { _injector: Injector })._injector;
  const snap = doc.getDocumentDataModel().getSnapshot();
  const drawings = snap.drawings as Record<string, unknown> | undefined;
  if (!drawings || !drawings[imageId] || isNonImageDrawingBlock(snap, imageId)) {
    return null;
  }
  return new FDocumentImage(doc, imageId, injector);
}

function standaloneGetImages(doc: FDocument): FDocumentImage[] {
  const injector = (doc as unknown as { _injector: Injector })._injector;
  const snap = doc.getDocumentDataModel().getSnapshot();
  const drawings = (snap.drawings ?? {}) as Record<string, unknown>;
  const orderedIds = [
    ...(snap.drawingsOrder ?? []),
    ...Object.keys(drawings).filter((k) => !(snap.drawingsOrder ?? []).includes(k)),
  ];
  const seen = new Set<string>();
  const images: FDocumentImage[] = [];
  for (const id of orderedIds) {
    if (seen.has(id) || !drawings[id]) continue;
    seen.add(id);
    if (isNonImageDrawingBlock(snap, id)) continue;
    images.push(new FDocumentImage(doc, id, injector));
  }
  return images;
}

function patchFDocumentImageAccessors(proto: Record<string, any>): void {
  if (typeof proto.insertImage === 'function' && !proto.insertImage.__yudaoImgCommentWrapped) {
    const origInsert = proto.insertImage;
    const wrappedInsert = async function (this: FDocument, ...args: any[]) {
      const first = args[0];
      if (first && typeof first === 'object' && typeof (first as IFDocumentInsertImageOptions).source === 'string') {
        return standaloneInsertImage(this, first as IFDocumentInsertImageOptions);
      }
      try {
        const res = await origInsert.apply(this, args);
        if (res) {
          return ensureImageThreadCommentMethodsInstalled(res);
        }
      } catch {
        // Fall through to standalone snapshot insertion when headless image probing rejects
      }
      if (typeof first === 'string' && first.trim()) {
        return standaloneInsertImage(this, { source: first });
      }
      return null;
    };
    (wrappedInsert as any).__yudaoImgCommentWrapped = true;
    proto.insertImage = wrappedInsert;
  } else if (typeof proto.insertImage !== 'function') {
    const fallbackInsert = function (
      this: FDocument,
      optionsOrSource: IFDocumentInsertImageOptions | string
    ) {
      const normalized =
        typeof optionsOrSource === 'string' ? { source: optionsOrSource } : optionsOrSource;
      return standaloneInsertImage(this, normalized);
    };
    (fallbackInsert as any).__yudaoImgCommentWrapped = true;
    proto.insertImage = fallbackInsert;
  }

  if (typeof proto.getImage === 'function' && !proto.getImage.__yudaoImgCommentWrapped) {
    const origGet = proto.getImage;
    const wrappedGet = function (this: FDocument, ...args: any[]) {
      const res = origGet.apply(this, args);
      if (res) {
        return ensureImageThreadCommentMethodsInstalled(res);
      }
      return typeof args[0] === 'string' ? standaloneGetImage(this, args[0]) : null;
    };
    (wrappedGet as any).__yudaoImgCommentWrapped = true;
    proto.getImage = wrappedGet;
  } else if (typeof proto.getImage !== 'function') {
    const fallbackGet = function (this: FDocument, imageId: string) {
      return standaloneGetImage(this, imageId);
    };
    (fallbackGet as any).__yudaoImgCommentWrapped = true;
    proto.getImage = fallbackGet;
  }

  if (typeof proto.getImages === 'function' && !proto.getImages.__yudaoImgCommentWrapped) {
    const origGetAll = proto.getImages;
    const wrappedGetAll = function (this: FDocument, ...args: any[]) {
      const list = origGetAll.apply(this, args);
      const merged: any[] = [];
      const seen = new Set<string>();
      if (Array.isArray(list)) {
        for (const item of list) {
          ensureImageThreadCommentMethodsInstalled(item);
          const id = item?.getId?.() ?? item?.id;
          if (id) seen.add(id);
          merged.push(item);
        }
      }
      for (const extra of standaloneGetImages(this)) {
        if (!seen.has(extra.getId())) {
          merged.push(extra);
        }
      }
      return merged;
    };
    (wrappedGetAll as any).__yudaoImgCommentWrapped = true;
    proto.getImages = wrappedGetAll;
  } else if (typeof proto.getImages !== 'function') {
    const fallbackGetAll = function (this: FDocument) {
      return standaloneGetImages(this);
    };
    (fallbackGetAll as any).__yudaoImgCommentWrapped = true;
    proto.getImages = fallbackGetAll;
  }
}

patchFDocumentImageAccessors(FDocument.prototype as unknown as Record<string, any>);

const origFDocumentExtend = FDocument.extend.bind(FDocument);
if (!(origFDocumentExtend as any).__yudaoImgCommentExtendHooked) {
  const hookedExtend = function (source: any): void {
    origFDocumentExtend(source);
    patchFDocumentImageAccessors(FDocument.prototype as unknown as Record<string, any>);
  };
  (hookedExtend as any).__yudaoImgCommentExtendHooked = true;
  FDocument.extend = hookedExtend;
}

declare module '@univerjs/docs-drawing/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FDocumentImage extends IFDocumentImageThreadCommentMixin {}
}

declare module '@univerjs/docs/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FDocument extends IFDocumentImageFacadeMixin {}
}
