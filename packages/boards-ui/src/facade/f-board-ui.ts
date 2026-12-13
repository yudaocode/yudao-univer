import { ICommandService } from '@univerjs/core';
import { FEnum } from '@univerjs/core/facade';
import {
  BoardInteractionMode,
  type IBoardElementFindResult,
  IBoardSelectionService,
  type IBoardSettings,
  type IBoardViewportPoint,
  UpdateBoardPropsCommand,
} from '@yudaocode/univer-boards';
import { FBoard } from '@yudaocode/univer-boards/facade';
import {
  findBoardElementsByNormalizedText,
  getOrCreateBoardUIRuntime,
  IBoardUIRuntimeRegistry,
  peekBoardUIRuntime,
} from '@yudaocode/univer-boards-ui';

export interface IFBoardsUIEnumMixin {
  BoardInteractionMode: typeof BoardInteractionMode;
}

export class FBoardsUIEnumMixin implements IFBoardsUIEnumMixin {
  get BoardInteractionMode(): typeof BoardInteractionMode {
    return BoardInteractionMode;
  }
}

FEnum.extend(FBoardsUIEnumMixin);

const cachedEnumSingleton = (
  FEnum as unknown as { _instance?: Record<string, unknown> }
)._instance;
if (cachedEnumSingleton) {
  cachedEnumSingleton.BoardInteractionMode = BoardInteractionMode;
}

export interface IFBoardUIMixin {
  getInteractionMode(): BoardInteractionMode;
  setInteractionMode(mode: BoardInteractionMode): boolean;
  getSettings(): IBoardSettings;
  setSettings(settings: Partial<IBoardSettings>): boolean;
  getObjectListPanelOpen(): boolean;
  setObjectListPanelOpen(open: boolean): boolean;
  findElementsByText(
    query: string | RegExp,
    options?: { caseSensitive?: boolean; includeHidden?: boolean }
  ): IBoardElementFindResult[];
  focusElement(
    elementId: string,
    viewportPoint?: Partial<IBoardViewportPoint> & { zoom?: number; select?: boolean }
  ): boolean;
  getElementViewportPoint(elementId: string): IBoardViewportPoint | null;
}

export class FBoardUIMixin extends FBoard implements IFBoardUIMixin {
  private _resolveUIRuntimeEntry() {
    const unitId = this.getId();
    if (this._injector.has(IBoardUIRuntimeRegistry)) {
      return this._injector.get(IBoardUIRuntimeRegistry).get(unitId);
    }
    return peekBoardUIRuntime(unitId);
  }

  private _ensureUIRuntimeEntry() {
    const unitId = this.getId();
    if (this._injector.has(IBoardUIRuntimeRegistry)) {
      return this._injector.get(IBoardUIRuntimeRegistry).getOrCreate(unitId);
    }
    return getOrCreateBoardUIRuntime(unitId);
  }

  override getInteractionMode(): BoardInteractionMode {
    const runtime = this._resolveUIRuntimeEntry();
    if (runtime?.isMounted()) {
      return runtime.getInteractionMode();
    }
    const stored = this.getModel().getSnapshot().settings?.interactionMode;
    if (stored) {
      return stored;
    }
    if (runtime) {
      return runtime.getInteractionMode();
    }
    return this.getPermission().isReadOnly()
      ? BoardInteractionMode.Viewing
      : BoardInteractionMode.Editing;
  }

  override setInteractionMode(mode: BoardInteractionMode): boolean {
    const runtime = this._ensureUIRuntimeEntry();
    // Commit active inline text editing before switching interaction modes
    runtime.commitActiveEdit();
    if (this._injector.has(IBoardSelectionService)) {
      const sel = this._injector.get(IBoardSelectionService);
      if (sel.getEditingElementId()) {
        sel.setEditingElement(null);
      }
      if (mode === BoardInteractionMode.Viewing && sel.getActiveTool() !== 'hand') {
        sel.setActiveTool('select');
      }
    }
    runtime.setInteractionMode(mode);
    return this.setSettings({ interactionMode: mode });
  }

  override getSettings(): IBoardSettings {
    const snap = this.getModel().getSnapshot();
    const runtime = this._resolveUIRuntimeEntry();
    const runtimeSettings = runtime?.isMounted() ? runtime.getSettings() : undefined;
    const gridStyle = runtimeSettings?.gridStyle ?? snap.gridStyle;
    const gridVisible =
      runtimeSettings?.gridVisible ??
      snap.settings?.gridVisible ??
      gridStyle !== 'none';

    return {
      snapToGrid: runtimeSettings?.snapToGrid ?? snap.snapToGrid ?? true,
      gridVisible,
      gridSize: runtimeSettings?.gridSize ?? snap.settings?.gridSize ?? 24,
      gridStyle,
      darkCanvas: runtimeSettings?.darkCanvas ?? snap.settings?.darkCanvas ?? false,
      minimapVisible:
        runtimeSettings?.minimapVisible ?? snap.settings?.minimapVisible ?? true,
      rulerVisible: runtimeSettings?.rulerVisible ?? snap.settings?.rulerVisible ?? false,
      interactionMode: this.getInteractionMode(),
      objectListPanelOpen: this.getObjectListPanelOpen(),
      autoCaptureContainers:
        runtimeSettings?.autoCaptureContainers ??
        snap.settings?.autoCaptureContainers ??
        true,
      ...(snap.settings ?? {}),
      ...(runtimeSettings ?? {}),
    };
  }

  override setSettings(settings: Partial<IBoardSettings>): boolean {
    const runtime = this._ensureUIRuntimeEntry();
    if (
      settings.interactionMode !== undefined &&
      settings.interactionMode !== runtime.getInteractionMode()
    ) {
      runtime.commitActiveEdit();
      if (this._injector.has(IBoardSelectionService)) {
        const sel = this._injector.get(IBoardSelectionService);
        if (sel.getEditingElementId()) {
          sel.setEditingElement(null);
        }
      }
    }
    runtime.setSettings(settings);

    const patch: Record<string, unknown> = {
      settings,
    };
    if (settings.snapToGrid !== undefined) {
      patch.snapToGrid = settings.snapToGrid;
    }
    if (settings.gridStyle !== undefined) {
      patch.gridStyle = settings.gridStyle;
    } else if (settings.gridVisible !== undefined) {
      const currentGrid = this.getModel().getSnapshot().gridStyle;
      patch.gridStyle = settings.gridVisible
        ? currentGrid && currentGrid !== 'none'
          ? currentGrid
          : 'dots'
        : 'none';
    }
    if (settings.darkCanvas !== undefined) {
      patch.backgroundColor = settings.darkCanvas ? '#0F172A' : '#F8FAFC';
    }

    return this._execPropsPatch(patch);
  }

  private _execPropsPatch(patch: Record<string, unknown>): boolean {
    if (this._injector.has(ICommandService)) {
      return this._injector.get(ICommandService).syncExecuteCommand(UpdateBoardPropsCommand.id, {
        unitId: this.getId(),
        patch,
      });
    }
    this.getModel().__updateBoardProps(patch);
    return true;
  }

  override getObjectListPanelOpen(): boolean {
    const runtime = this._resolveUIRuntimeEntry();
    if (runtime?.isMounted()) {
      return runtime.getObjectListPanelOpen();
    }
    const stored = this.getModel().getSnapshot().settings?.objectListPanelOpen;
    if (stored !== undefined) {
      return stored;
    }
    return runtime ? runtime.getObjectListPanelOpen() : true;
  }

  override setObjectListPanelOpen(open: boolean): boolean {
    const runtime = this._ensureUIRuntimeEntry();
    runtime.setObjectListPanelOpen(open);
    return this.setSettings({ objectListPanelOpen: open });
  }

  override findElementsByText(
    query: string | RegExp,
    options?: { caseSensitive?: boolean; includeHidden?: boolean }
  ): IBoardElementFindResult[] {
    return findBoardElementsByNormalizedText(this.getModel().getSnapshot(), query, options);
  }

  override focusElement(
    elementId: string,
    viewportPoint?: Partial<IBoardViewportPoint> & { zoom?: number; select?: boolean }
  ): boolean {
    const center = this.getElementCenter(elementId);
    if (!center) {
      return false;
    }

    const runtime = this._ensureUIRuntimeEntry();
    const liveVp = runtime.isMounted() ? runtime.getViewport() : null;
    const modelVp = this.getModel().getViewport();
    const effectiveVp = this._injector.has(IBoardSelectionService)
      ? this._injector.get(IBoardSelectionService).resolveEffectiveViewport(modelVp)
      : modelVp;

    const vpWidth = liveVp?.width ?? 1200;
    const vpHeight = liveVp?.height ?? 800;
    const nextZoom = Math.max(
      0.1,
      Math.min(4, viewportPoint?.zoom ?? liveVp?.zoom ?? effectiveVp.zoom ?? 1)
    );
    const targetX = typeof viewportPoint?.x === 'number' ? viewportPoint.x : vpWidth / 2;
    const targetY = typeof viewportPoint?.y === 'number' ? viewportPoint.y : vpHeight / 2;
    const nextPanX = targetX - center.x * nextZoom;
    const nextPanY = targetY - center.y * nextZoom;

    if (viewportPoint?.select !== false) {
      this.selectElements([elementId]);
    }
    const ok = this.setViewport({
      panX: nextPanX,
      panY: nextPanY,
      zoom: nextZoom,
    });
    runtime.setViewport({
      panX: nextPanX,
      panY: nextPanY,
      zoom: nextZoom,
    });
    return ok;
  }

  override getElementViewportPoint(elementId: string): IBoardViewportPoint | null {
    const center = this.getElementCenter(elementId);
    if (!center) {
      return null;
    }
    const runtime = this._resolveUIRuntimeEntry();
    const modelVp = this.getModel().getViewport();
    const effectiveModelVp = this._injector.has(IBoardSelectionService)
      ? this._injector.get(IBoardSelectionService).resolveEffectiveViewport(modelVp)
      : modelVp;
    const vp = runtime?.isMounted() ? runtime.getViewport() : effectiveModelVp;

    return {
      x: center.x * vp.zoom + vp.panX,
      y: center.y * vp.zoom + vp.panY,
    };
  }
}

FBoard.extend(FBoardUIMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFBoardsUIEnumMixin {}
}

declare module '@yudaocode/univer-boards/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FBoard extends IFBoardUIMixin {}
}
