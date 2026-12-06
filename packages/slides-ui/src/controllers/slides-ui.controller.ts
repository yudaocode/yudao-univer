import { Disposable, ICommandService, Inject, toDisposable } from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import { ISlideSelectionService } from '@yudaocode/univer-slides';
import { SLIDE_ICON_MAP } from '../icons/slides-icons';
import {
  AdjustSlidesZoomOperation,
  ExportSlidesImagesOperation,
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  GoToSlidePresentationOperation,
  ImportSlidesPptxOperation,
  NextSlidePresentationOperation,
  OpenSlidesPrintDialogOperation,
  openSlidesInspectorSidebar,
  PreviousSlidePresentationOperation,
  SLIDES_INSPECTOR_COMPONENT_KEY,
  StartSlidePresentationOperation,
  StartSlideShowOperation,
  StopSlidePresentationOperation,
  ToggleSlideMasterViewOperation,
  ToggleSlidesFindReplaceOperation,
  ToggleSlidesGridOperation,
  ToggleSlidesInspectorOperation,
  ToggleSlidesSnapOperation,
  ToggleSlidesSpeakerNotesOperation,
} from '../operations/slides-ui.operation';
import { SlidesStatusBar } from '../views/footer/SlidesStatusBar';
import { SlidesInspectorPanel } from '../views/inspector/SlidesInspectorPanel';
import { SlidesLeftSidebar } from '../views/left-sidebar/SlidesLeftSidebar';
import { SlidesPresenterAndModalsHost } from '../views/presenter/SlidesPresenterModal';
import { SlidesCanvasStage } from '../views/stage/SlidesCanvasStage';
import { slidesMenuSchema, slidesRootMenuExtension } from './menu.schema';

export type MergeShapeFontResolver = (
  font: string,
  unitId: string,
  text: string
) => ArrayBuffer | undefined | Promise<ArrayBuffer | undefined>;

export interface IUniverSlidesUIConfig {
  /** Whether to open the right inspector sidebar automatically when the workbench loads */
  defaultOpenInspector?: boolean;
  /** Controls whether interactive slide editing UI & Ribbon menus are enabled (`true` by default; `false` enters viewer mode) */
  editor?: {
    enabled?: boolean;
  };
  /** Optional custom font binary resolver used when converting text boxes to vector paths during Shape Merge */
  mergeShapeFontResolver?: MergeShapeFontResolver;
}

export class SlidesUIController extends Disposable {
  private _openInspectorTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(
    private readonly _config: Partial<IUniverSlidesUIConfig>,
    @ICommandService private readonly _commandService: ICommandService,
    @IMenuManagerService private readonly _menuManagerService: IMenuManagerService,
    @IUIPartsService private readonly _uiPartsService: IUIPartsService,
    @ISidebarService private readonly _sidebarService: ISidebarService,
    @ISlideSelectionService private readonly _selectionService: ISlideSelectionService,
    @Inject(ComponentManager) private readonly _componentManager: ComponentManager,
    @Inject(IconManager) private readonly _iconManager: IconManager
  ) {
    super();

    const editorEnabled = this._config.editor?.enabled !== false;
    this._selectionService.setEditorEnabled(editorEnabled);

    this._initIcons();
    this._initComponents();
    this._initOperations();
    if (editorEnabled) {
      this._initMenus();
    }
    this._initWorkbenchParts();

    if (editorEnabled && this._config.defaultOpenInspector) {
      this._openInspectorTimer = setTimeout(() => {
        this._openInspectorTimer = null;
        if (!this._disposed) {
          openSlidesInspectorSidebar(this._sidebarService);
        }
      }, 100);
      this.disposeWithMe(
        toDisposable(() => {
          if (this._openInspectorTimer !== null) {
            clearTimeout(this._openInspectorTimer);
            this._openInspectorTimer = null;
          }
        })
      );
    }
  }

  getConfig(): Partial<IUniverSlidesUIConfig> {
    return this._config;
  }

  private _initIcons(): void {
    this.disposeWithMe(this._iconManager.register(SLIDE_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(SLIDES_INSPECTOR_COMPONENT_KEY, SlidesInspectorPanel)
    );
  }

  private _initOperations(): void {
    const operations = [
      ToggleSlidesInspectorOperation,
      ToggleSlidesFindReplaceOperation,
      StartSlideShowOperation,
      StartSlidePresentationOperation,
      NextSlidePresentationOperation,
      PreviousSlidePresentationOperation,
      GoToSlidePresentationOperation,
      StopSlidePresentationOperation,
      OpenSlidesPrintDialogOperation,
      AdjustSlidesZoomOperation,
      ToggleSlidesGridOperation,
      ToggleSlidesSnapOperation,
      ToggleSlidesSpeakerNotesOperation,
      ToggleSlideMasterViewOperation,
      ExportSlidesPptxOperation,
      ExportSlidesPdfOperation,
      ExportSlidesImagesOperation,
      ImportSlidesPptxOperation,
    ];
    for (const op of operations) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initMenus(): void {
    this._menuManagerService.appendRootMenu(slidesRootMenuExtension);
    this._menuManagerService.mergeMenu(slidesMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () => SlidesLeftSidebar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.CONTENT, () => SlidesCanvasStage)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.FOOTER, () => SlidesStatusBar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(
        BuiltInUIPart.GLOBAL,
        () => SlidesPresenterAndModalsHost
      )
    );
  }
}
