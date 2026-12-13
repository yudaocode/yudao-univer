import {
  generateRandomId,
  type ICommandService,
  type IDocumentData,
  Injector,
  Tools,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddSlideCommentCommand,
  canEditSlideObject,
  canEditSlidePage,
  canEditSlidePresentation,
  DeleteSlideElementsCommand,
  documentDataToPlainText,
  getSlideElementPermissionObjectId,
  getSlidePagePermissionObjectId,
  type IObjectPermissionBatchResult,
  type IObjectPermissionChange,
  type IObjectPermissionPolicy,
  type IShapeData,
  type ISlideCommentThread,
  type ISlideDeckPermissionConfig,
  type ISlideDrawingTransform,
  type ISlideElement,
  type ISlideGroupElement,
  type ISlideMediaBookmark,
  type ISlideMediaElement,
  type ISlideTableCell,
  plainTextToDocumentData,
  ReorderSlideElementLayerCommand,
  SetSlidePermissionsCommand,
  type SlideChartType,
  type SlideElementType,
  type SlideUnitModel,
  type SlideUnitPermissionAction,
  UngroupSlideElementsCommand,
  UpdateSlideElementsCommand,
} from '@yudaocode/univer-slides';

export class FPresentationPermission extends FBase {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService
  ) {
    super();
  }

  get unitId(): string {
    return this._model.getUnitId();
  }

  getConfig(): ISlideDeckPermissionConfig {
    return this._model.save().permissions ?? {};
  }

  private _patch(patch: Partial<ISlideDeckPermissionConfig>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
        unitId: this._model.getUnitId(),
        patch,
      })
    );
  }

  isReadOnly(): boolean {
    return Boolean(this.getConfig().readOnly);
  }

  setReadOnly(): Promise<void>;
  setReadOnly(readOnly: boolean): boolean;
  setReadOnly(readOnly?: boolean): Promise<void> | boolean {
    if (readOnly === undefined) {
      this._patch({ readOnly: true });
      return Promise.resolve();
    }
    return this._patch({ readOnly });
  }

  async setEditable(editable = true): Promise<void> {
    this._patch({ readOnly: !editable });
  }

  getPoint(action: SlideUnitPermissionAction): boolean {
    const cfg = this.getConfig();
    const key = String(action);
    if (cfg.points && key in cfg.points) {
      return Boolean(cfg.points[key]);
    }
    return !cfg.readOnly;
  }

  async setPoint(action: SlideUnitPermissionAction, value: boolean): Promise<void> {
    const cfg = this.getConfig();
    const nextPoints = { ...(cfg.points ?? {}), [String(action)]: Boolean(value) };
    this._patch({ points: nextPoints });
  }

  async setObjectPermissions(changes: IObjectPermissionChange[]): Promise<IObjectPermissionBatchResult> {
    const cfg = this.getConfig();
    const nextPolicies: Record<string, IObjectPermissionPolicy> = {
      ...(cfg.objectPolicies ?? {}),
    };
    const nextProtected = new Set(cfg.protectedSlideIds ?? []);
    const nextLocked = new Set(cfg.lockedElementIds ?? []);
    const succeeded: string[] = [];
    const failed: Array<{ objectId: string; error: string }> = [];

    for (const change of changes ?? []) {
      if (!change?.objectId) {
        failed.push({ objectId: '', error: 'Missing objectId' });
        continue;
      }
      if (change.policy === null) {
        delete nextPolicies[change.objectId];
        if (change.objectId.startsWith('slide:page:')) {
          nextProtected.delete(change.objectId.slice('slide:page:'.length));
        } else if (change.objectId.startsWith('slide:element:')) {
          const parts = change.objectId.split(':');
          if (parts[3]) nextLocked.delete(parts[3]);
        }
      } else {
        nextPolicies[change.objectId] = Tools.deepClone(change.policy);
        const readOnlyObj = change.policy.edit !== 'all';
        if (change.objectId.startsWith('slide:page:')) {
          const sid = change.objectId.slice('slide:page:'.length);
          if (readOnlyObj) nextProtected.add(sid);
          else nextProtected.delete(sid);
        } else if (change.objectId.startsWith('slide:element:')) {
          const parts = change.objectId.split(':');
          if (parts[3]) {
            if (readOnlyObj) nextLocked.add(parts[3]);
            else nextLocked.delete(parts[3]);
          }
        }
      }
      succeeded.push(change.objectId);
    }

    this._patch({
      objectPolicies: nextPolicies,
      protectedSlideIds: Array.from(nextProtected),
      lockedElementIds: Array.from(nextLocked),
    });

    return { succeeded, failed };
  }

  getProtectedSlideIds(): string[] {
    return [...(this.getConfig().protectedSlideIds ?? [])];
  }

  isSlideProtected(slideId: string): boolean {
    return Boolean(this.getConfig().protectedSlideIds?.includes(slideId));
  }

  protectSlide(slideId: string): boolean {
    const cur = new Set(this.getConfig().protectedSlideIds ?? []);
    cur.add(slideId);
    return this._patch({ protectedSlideIds: Array.from(cur) });
  }

  unprotectSlide(slideId: string): boolean {
    const next = (this.getConfig().protectedSlideIds ?? []).filter((id) => id !== slideId);
    return this._patch({ protectedSlideIds: next });
  }

  getAllowedEditors(): string[] {
    return [...(this.getConfig().allowedEditors ?? [])];
  }

  setAllowedEditors(allowedEditors: string[], currentActor?: string): boolean {
    return this._patch({
      allowedEditors: [...allowedEditors],
      ...(currentActor !== undefined ? { currentActor } : {}),
    });
  }

  setCurrentActor(currentActor?: string): boolean {
    return this._patch({ currentActor });
  }

  canEdit(actor?: string): boolean {
    return canEditSlidePresentation(this.getConfig(), actor);
  }

  canEditSlide(slideId: string, actor?: string): boolean {
    return canEditSlidePage(this._model.save(), slideId, actor);
  }
}

export class FSlideObjectPermission extends FBase {
  readonly objectId: string;

  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _slideId: string,
    private readonly _elementId: string,
    explicitObjectId?: string
  ) {
    super();
    this.objectId =
      explicitObjectId ??
      (this._elementId
        ? getSlideElementPermissionObjectId(this._slideId, this._elementId)
        : getSlidePagePermissionObjectId(this._slideId));
  }

  get unitId(): string {
    return this._model.getUnitId();
  }

  getSlideId(): string {
    return this._slideId;
  }

  getElementId(): string {
    return this._elementId;
  }

  isLocked(): boolean {
    const snap = this._model.save();
    const policy = snap.permissions?.objectPolicies?.[this.objectId];
    if (policy && policy.edit !== 'all') return true;
    if (!this._elementId) {
      return Boolean(snap.permissions?.protectedSlideIds?.includes(this._slideId));
    }
    if (snap.permissions?.lockedElementIds?.includes(this._elementId)) return true;
    return Boolean(snap.slides[this._slideId]?.elements[this._elementId]?.locked);
  }

  isReadOnly(): boolean {
    return this.isLocked();
  }

  setLocked(locked: boolean): boolean {
    const snap = this._model.save();
    if (!this._elementId && this._slideId) {
      const curProtected = new Set(snap.permissions?.protectedSlideIds ?? []);
      if (locked) curProtected.add(this._slideId);
      else curProtected.delete(this._slideId);
      const nextPolicies = { ...(snap.permissions?.objectPolicies ?? {}) };
      nextPolicies[this.objectId] = { edit: locked ? 'owner' : 'all' };
      return Boolean(
        this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
          unitId: this._model.getUnitId(),
          patch: {
            protectedSlideIds: Array.from(curProtected),
            objectPolicies: nextPolicies,
          },
        })
      );
    }

    const curSet = new Set(snap.permissions?.lockedElementIds ?? []);
    if (this._elementId) {
      if (locked) curSet.add(this._elementId);
      else curSet.delete(this._elementId);
    }
    const nextPolicies = { ...(snap.permissions?.objectPolicies ?? {}) };
    nextPolicies[this.objectId] = { edit: locked ? 'owner' : 'all' };

    return Boolean(
      this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
        unitId: this._model.getUnitId(),
        patch: {
          lockedElementIds: Array.from(curSet),
          objectPolicies: nextPolicies,
        },
      })
    );
  }

  setReadOnly(): Promise<void>;
  setReadOnly(readOnly: boolean): boolean;
  setReadOnly(readOnly?: boolean): Promise<void> | boolean {
    if (readOnly === undefined) {
      this.setLocked(true);
      return Promise.resolve();
    }
    return this.setLocked(readOnly);
  }

  async setEditable(editable = true): Promise<void> {
    this.setLocked(!editable);
  }

  getPolicy(): IObjectPermissionPolicy | undefined {
    const snap = this._model.save();
    const policy = snap.permissions?.objectPolicies?.[this.objectId];
    if (policy) return Tools.deepClone(policy);
    return { edit: this.isLocked() ? 'owner' : 'all' };
  }

  async setPolicy(policy: IObjectPermissionPolicy | null): Promise<void> {
    const snap = this._model.save();
    const nextPolicies = { ...(snap.permissions?.objectPolicies ?? {}) };
    if (policy === null) {
      delete nextPolicies[this.objectId];
      this.setLocked(false);
    } else {
      nextPolicies[this.objectId] = Tools.deepClone(policy);
      this.setLocked(policy.edit !== 'all');
    }
    this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { objectPolicies: nextPolicies },
    });
  }

  getPoint(action: SlideUnitPermissionAction): boolean {
    const snap = this._model.save();
    const compositeKey = `${this.objectId}:${String(action)}`;
    if (snap.permissions?.points && compositeKey in snap.permissions.points) {
      return Boolean(snap.permissions.points[compositeKey]);
    }
    return !this.isLocked();
  }

  async setPoint(action: SlideUnitPermissionAction, value: boolean): Promise<void> {
    const snap = this._model.save();
    const compositeKey = `${this.objectId}:${String(action)}`;
    const nextPoints = {
      ...(snap.permissions?.points ?? {}),
      [compositeKey]: Boolean(value),
    };
    this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { points: nextPoints },
    });
  }

  lock(): boolean {
    return this.setLocked(true);
  }

  unlock(): boolean {
    return this.setLocked(false);
  }

  canEdit(actor?: string): boolean {
    if (!this._elementId && this._slideId) {
      return canEditSlidePage(this._model.save(), this._slideId, actor);
    }
    if (!this._elementId) {
      return !this.isLocked() && canEditSlidePresentation(this._model.save().permissions, actor);
    }
    return canEditSlideObject(this._model.save(), this._slideId, this._elementId, actor);
  }
}

export class FPageElement extends FBase {
  private _fallbackInjector?: Injector;

  constructor(
    protected readonly _model: SlideUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _slideId: string,
    protected readonly _elementId: string,
    protected readonly _detachedSnapshot?: ISlideElement,
    protected readonly _injector?: Injector
  ) {
    super();
  }

  // Raw property getters for backwards compatibility with array element inspection (`el.id`, `el.x`, etc.)
  get id(): string {
    return this._elementId;
  }

  get elementId(): string {
    return this._elementId;
  }

  get unitId(): string {
    return this._model.getUnitId();
  }

  get subUnitId(): string {
    return this._slideId;
  }

  get slideModel(): SlideUnitModel {
    return this._model;
  }

  get injector(): Injector {
    return this._injector ?? (this._fallbackInjector ??= new Injector());
  }

  get type(): SlideElementType {
    return this.getData()?.type ?? 'shape';
  }

  get x(): number {
    return this.getData()?.x ?? 0;
  }

  get y(): number {
    return this.getData()?.y ?? 0;
  }

  get left(): number {
    return this.getData()?.x ?? 0;
  }

  get top(): number {
    return this.getData()?.y ?? 0;
  }

  get width(): number {
    return this.getData()?.width ?? 0;
  }

  get height(): number {
    return this.getData()?.height ?? 0;
  }

  get rotation(): number {
    return this.getRotation();
  }

  get name(): string | undefined {
    return this.getData()?.name;
  }

  get text(): string | undefined {
    const d = this.getData() as { text?: string } | undefined;
    return d?.text;
  }

  get rows(): number | undefined {
    const d = this.getData();
    return d?.type === 'table' ? d.rows : undefined;
  }

  get cols(): number | undefined {
    const d = this.getData();
    return d?.type === 'table' ? d.cols : undefined;
  }

  get cells(): ISlideTableCell[][] | undefined {
    const d = this.getData();
    return d?.type === 'table' ? d.cells : undefined;
  }

  getId(): string {
    return this._elementId;
  }

  getElementId(): string {
    return this._elementId;
  }

  getSlideId(): string {
    return this._slideId;
  }

  getPageId(): string {
    return this._slideId;
  }

  getUnitId(): string {
    return this._model.getUnitId();
  }

  getData(): ISlideElement | undefined {
    return this._model.getElement(this._slideId, this._elementId) ?? this._detachedSnapshot;
  }

  getSnapshot(): ISlideElement | undefined {
    const d = this.getData();
    return d ? Tools.deepClone(d) : undefined;
  }

  getType(): SlideElementType | SlideChartType {
    return this.getData()?.type ?? 'shape';
  }

  getBounds(): { x: number; y: number; width: number; height: number } {
    const el = this.getData();
    return {
      x: el?.x ?? 0,
      y: el?.y ?? 0,
      width: el?.width ?? 0,
      height: el?.height ?? 0,
    };
  }

  getTransform(): ISlideDrawingTransform {
    const el = this.getData();
    return {
      left: el?.x ?? 0,
      top: el?.y ?? 0,
      width: el?.width ?? 0,
      height: el?.height ?? 0,
      rotation: el?.rotation ?? 0,
      flipX: el?.transform?.flipX ?? false,
      flipY: el?.transform?.flipY ?? false,
    };
  }

  setTransform(transform: Partial<ISlideDrawingTransform>): this {
    const cur = this.getTransform();
    const nextTf: ISlideDrawingTransform = {
      ...cur,
      ...transform,
    };
    this._patchElement({
      x: nextTf.left ?? cur.left ?? 0,
      y: nextTf.top ?? cur.top ?? 0,
      width: nextTf.width ?? cur.width ?? 100,
      height: nextTf.height ?? cur.height ?? 100,
      rotation: nextTf.rotation ?? 0,
      transform: nextTf,
    });
    return this;
  }

  setBounds(bounds: { x?: number; y?: number; width?: number; height?: number }): boolean {
    const patch: Partial<ISlideElement> = {};
    if (bounds.x !== undefined) patch.x = bounds.x;
    if (bounds.y !== undefined) patch.y = bounds.y;
    if (bounds.width !== undefined) patch.width = bounds.width;
    if (bounds.height !== undefined) patch.height = bounds.height;
    return this._patchElement(patch);
  }

  getRotation(): number {
    return this.getData()?.rotation ?? 0;
  }

  setRotation(deg: number): boolean | this {
    return this._patchElement({ rotation: deg });
  }

  getName(): string {
    return this.getData()?.name ?? '';
  }

  setName(name: string): this {
    this._patchElement({ name });
    return this;
  }

  getDescription(): string {
    const el = this.getData();
    return el?.description ?? el?.altText ?? '';
  }

  setDescription(description: string): this {
    this._patchElement({ description, altText: description });
    return this;
  }

  setPosition(left: number, top: number): this {
    return this.setTransform({ left, top });
  }

  setSize(width: number, height: number): this {
    return this.setTransform({
      width: Math.max(1, width),
      height: Math.max(1, height),
    });
  }

  isSelectable(): boolean {
    const el = this.getData();
    if (!el) return false;
    return el.selectable !== false && !el.locked;
  }

  setSelectable(selectable: boolean): this {
    this._patchElement({ selectable, locked: !selectable });
    return this;
  }

  isVisible(): boolean {
    const el = this.getData();
    if (!el) return false;
    return el.visible !== false && !el.hidden;
  }

  setVisible(visible: boolean): this {
    this._patchElement({ visible, hidden: !visible });
    return this;
  }

  getRichText(): string {
    const el = this.getData();
    if (!el) return '';
    if (el.shapeData?.shapeText?.text !== undefined) {
      return el.shapeData.shapeText.text;
    }
    if (el.shapeData?.shapeText?.dataModel?.doc) {
      return documentDataToPlainText(el.shapeData.shapeText.dataModel.doc);
    }
    if ('text' in el && typeof el.text === 'string') {
      return el.text;
    }
    return '';
  }

  setRichText(text: string | Record<string, unknown>): this {
    const el = this.getData();
    if (!el) return this;
    let plain = '';
    let doc: IDocumentData | undefined;
    if (typeof text === 'string') {
      plain = text;
      doc = plainTextToDocumentData(plain);
    } else if (text && typeof text === 'object') {
      if ('body' in text && text.body && typeof text.body === 'object') {
        doc = Tools.deepClone(text as unknown as IDocumentData);
        plain = documentDataToPlainText(doc);
      } else if ('dataStream' in text && typeof text.dataStream === 'string') {
        plain = text.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n');
        doc = plainTextToDocumentData(plain);
      } else if ('text' in text && typeof text.text === 'string') {
        plain = text.text;
        doc = plainTextToDocumentData(plain);
      } else {
        plain = JSON.stringify(text);
        doc = plainTextToDocumentData(plain);
      }
    }
    const nextShapeData: IShapeData = {
      ...(el.shapeData ? Tools.deepClone(el.shapeData) : {}),
      shapeText: {
        ...(el.shapeData?.shapeText ? Tools.deepClone(el.shapeData.shapeText) : {}),
        isRichText: typeof text !== 'string',
        isHorizontal: true,
        text: plain,
        ...(doc ? { dataModel: { doc } } : {}),
      },
    };
    const patch: Record<string, unknown> = { shapeData: nextShapeData };
    if (el.type === 'text' || el.type === 'shape') {
      patch.text = plain;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  getAltText(): string {
    return this.getData()?.altText ?? '';
  }

  isDecorative(): boolean {
    return Boolean(this.getData()?.isDecorative);
  }

  setAltText(alt: string, isDecorative?: boolean): boolean {
    const patch: Partial<ISlideElement> = {
      altText: alt,
      ...(isDecorative !== undefined ? { isDecorative } : {}),
    };
    return this._patchElement(patch);
  }

  remove(): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementIds: [this._elementId],
      })
    );
  }

  delete(): boolean {
    return this.remove();
  }

  getObjectPermission(): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._model,
      this._commandService,
      this._slideId,
      this._elementId
    );
  }

  getPermission(): FSlideObjectPermission {
    return this.getObjectPermission();
  }

  async createCommentAsync(text: string, author?: string): Promise<ISlideCommentThread | null> {
    const ok = this._commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementId: this._elementId,
      text,
      author,
    });
    if (!ok) return null;
    const comments = this.getComments();
    return comments[comments.length - 1] ?? null;
  }

  getComments(): ISlideCommentThread[] {
    const slide = this._model.getSlide(this._slideId);
    return (slide?.comments ?? []).filter((c) => c.elementId === this._elementId);
  }

  async listCommentsAsync(): Promise<ISlideCommentThread[]> {
    return this.getComments();
  }

  protected _patchElement(patch: Partial<ISlideElement>, fullElement?: ISlideElement): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            ...(fullElement ? { element: fullElement } : { patch }),
          },
        ],
      })
    );
  }

  protected _reorderLayer(action: 'front' | 'back' | 'forward' | 'backward'): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlideElementLayerCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementId: this._elementId,
        action,
      })
    );
  }

  protected _setLayerIndex(targetIndex: number): boolean {
    const slide = this._model.getSlide(this._slideId);
    if (!slide) return false;
    const curIdx = slide.elementOrder.indexOf(this._elementId);
    if (curIdx < 0) return false;
    const clamped = Math.max(0, Math.min(slide.elementOrder.length - 1, targetIndex));
    if (clamped === curIdx) return true;
    const nextOrder = [...slide.elementOrder];
    nextOrder.splice(curIdx, 1);
    nextOrder.splice(clamped, 0, this._elementId);
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlideElementLayerCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementOrder: nextOrder,
      })
    );
  }
}

export class FSlideMedia extends FPageElement {
  getMediaData(): ISlideMediaElement | undefined {
    const el = this.getData();
    return el && (el.type === 'video' || el.type === 'audio') ? el : undefined;
  }

  getTrim(): { trimStartSec?: number; trimEndSec?: number } {
    const media = this.getMediaData();
    return {
      ...(media?.trimStartSec !== undefined ? { trimStartSec: media.trimStartSec } : {}),
      ...(media?.trimEndSec !== undefined ? { trimEndSec: media.trimEndSec } : {}),
    };
  }

  setTrim(startSec?: number, endSec?: number): boolean {
    if (!this.getMediaData()) return false;
    const normStart = startSec !== undefined ? Math.max(0, startSec) : undefined;
    const normEnd = endSec !== undefined ? Math.max(normStart ?? 0, endSec) : undefined;
    return this._patchElement({
      trimStartSec: normStart,
      trimEndSec: normEnd,
    } as Partial<ISlideMediaElement>);
  }

  getFade(): { fadeInMs?: number; fadeOutMs?: number } {
    const media = this.getMediaData();
    return {
      ...(media?.fadeInMs !== undefined ? { fadeInMs: media.fadeInMs } : {}),
      ...(media?.fadeOutMs !== undefined ? { fadeOutMs: media.fadeOutMs } : {}),
    };
  }

  setFade(fadeInMs?: number, fadeOutMs?: number): boolean {
    if (!this.getMediaData()) return false;
    return this._patchElement({
      fadeInMs: fadeInMs !== undefined ? Math.max(0, Math.round(fadeInMs)) : undefined,
      fadeOutMs: fadeOutMs !== undefined ? Math.max(0, Math.round(fadeOutMs)) : undefined,
    } as Partial<ISlideMediaElement>);
  }

  getVolume(): number {
    return this.getMediaData()?.volume ?? 1;
  }

  setVolume(volume: number): boolean {
    if (!this.getMediaData()) return false;
    const clamped = Number.isFinite(volume) ? Math.max(0, Math.min(1, volume)) : 1;
    return this._patchElement({ volume: clamped } as Partial<ISlideMediaElement>);
  }

  getBookmarks(): ISlideMediaBookmark[] {
    return Tools.deepClone(this.getMediaData()?.bookmarks ?? []);
  }

  addBookmark(timeSec: number, label: string, id?: string): ISlideMediaBookmark | null {
    const media = this.getMediaData();
    if (!media) return null;
    const bookmark: ISlideMediaBookmark = {
      id: id || `bmk-${generateRandomId(6)}`,
      timeSec: Math.max(0, Number((Number.isFinite(timeSec) ? timeSec : 0).toFixed(3))),
      label: String(label ?? '').trim() || 'Bookmark',
    };
    const nextBookmarks = [...Tools.deepClone(media.bookmarks ?? []), bookmark].sort(
      (a, b) => a.timeSec - b.timeSec
    );
    const ok = this._patchElement({ bookmarks: nextBookmarks } as Partial<ISlideMediaElement>);
    return ok ? Tools.deepClone(bookmark) : null;
  }

  removeBookmark(bookmarkId: string): boolean {
    const media = this.getMediaData();
    if (!media || !media.bookmarks?.some((b) => b.id === bookmarkId)) return false;
    const nextBookmarks = media.bookmarks.filter((b) => b.id !== bookmarkId);
    return this._patchElement({ bookmarks: nextBookmarks } as Partial<ISlideMediaElement>);
  }

  clearBookmarks(): boolean {
    if (!this.getMediaData()) return false;
    return this._patchElement({ bookmarks: [] } as Partial<ISlideMediaElement>);
  }
}

export class FGroup extends FPageElement {
  override getData(): ISlideGroupElement | undefined {
    const el = super.getData();
    return el && el.type === 'group' ? el : undefined;
  }

  getChildren(): FPageElement[] {
    const grp = this.getData();
    if (!grp?.children) return [];
    return grp.children.map(
      (child) =>
        new FPageElement(this._model, this._commandService, this._slideId, child.id, child, this._injector)
    );
  }

  override setPosition(x: number, y: number): this {
    this._patchElement({ x, y });
    return this;
  }

  moveTo(x: number, y: number): boolean {
    return this._patchElement({ x, y });
  }

  resize(width: number, height: number): boolean {
    return this._patchElement({ width, height });
  }

  ungroup(): FPageElement[] {
    const beforeIds = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      groupId: this._elementId,
    });
    if (!ok) return [];
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el) => !beforeIds.has(el.id))
      .map((el) => new FPageElement(this._model, this._commandService, this._slideId, el.id, undefined, this._injector));
  }
}
