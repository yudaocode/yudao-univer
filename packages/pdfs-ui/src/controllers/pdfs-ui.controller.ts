import { Disposable, ICommandService, Inject } from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import { PDF_ICON_MAP } from '../icons/pdf-icons';
import {
  AdjustPdfZoomOperation,
  InsertPdfPresetElementOperation,
  openPdfInspectorSidebar,
  OpenPdfPreviewOperation,
  PDF_INSPECTOR_COMPONENT_KEY,
  SavePdfToHostOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfCalibrationGridOperation,
  TogglePdfGridOperation,
  TogglePdfInspectorOperation,
  TogglePdfMarginsOperation,
  TogglePdfRulerOperation,
  TogglePdfSnapOperation,
  UpdatePdfUIFeaturesOperation,
  UploadBasePdfOperation,
} from '../operations/pdf-ui.operation';
import type { IUniverPdfsUIFeatures } from '../services/pdfs-ui-feature.service';
import { PdfCanvasView } from '../views/canvas/PdfCanvasView';
import { PdfStatusBar } from '../views/footer/PdfStatusBar';
import { PdfInspectorPanel } from '../views/inspector/PdfInspectorPanel';
import { PdfLeftSidebar } from '../views/left-sidebar/PdfLeftSidebar';
import { PdfPreviewModal } from '../views/preview/PdfPreviewModal';
import { pdfsMenuSchema, pdfsRootMenuExtension } from './menu.schema';

export interface IUniverPdfsUIConfig {
  /** Whether to open the right inspector sidebar by default when the editor loads */
  defaultOpenInspector?: boolean;
  /**
   * Optional enterprise report & print-overlay features (`datasetBinding`, `reportWidgets`, `basePdfOverlay`).
   * All default to `false` to preserve a clean, general-purpose Univer PDF editor out of the box.
   */
  features?: IUniverPdfsUIFeatures;
}

export class PdfsUIController extends Disposable {
  constructor(
    private readonly _config: Partial<IUniverPdfsUIConfig>,
    @ICommandService private readonly _commandService: ICommandService,
    @IMenuManagerService private readonly _menuManagerService: IMenuManagerService,
    @IUIPartsService private readonly _uiPartsService: IUIPartsService,
    @ISidebarService private readonly _sidebarService: ISidebarService,
    @Inject(ComponentManager) private readonly _componentManager: ComponentManager,
    @Inject(IconManager) private readonly _iconManager: IconManager
  ) {
    super();

    this._initIcons();
    this._initComponents();
    this._initOperations();
    this._initMenus();
    this._initWorkbenchParts();

    if (this._config.defaultOpenInspector) {
      setTimeout(() => openPdfInspectorSidebar(this._sidebarService), 100);
    }
  }

  private _initIcons(): void {
    this.disposeWithMe(this._iconManager.register(PDF_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(PDF_INSPECTOR_COMPONENT_KEY, PdfInspectorPanel)
    );
  }

  private _initOperations(): void {
    const operations = [
      TogglePdfInspectorOperation,
      OpenPdfPreviewOperation,
      UploadBasePdfOperation,
      SavePdfToHostOperation,
      SetPdfInteractionModeOperation,
      InsertPdfPresetElementOperation,
      TogglePdfRulerOperation,
      TogglePdfGridOperation,
      TogglePdfCalibrationGridOperation,
      TogglePdfMarginsOperation,
      TogglePdfSnapOperation,
      SwitchPdfDisplayUnitOperation,
      AdjustPdfZoomOperation,
      UpdatePdfUIFeaturesOperation,
    ];
    for (const op of operations) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initMenus(): void {
    this._menuManagerService.appendRootMenu(pdfsRootMenuExtension);
    this._menuManagerService.mergeMenu(pdfsMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () => PdfLeftSidebar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.CONTENT, () => PdfCanvasView)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.FOOTER, () => PdfStatusBar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => PdfPreviewModal)
    );
  }
}
