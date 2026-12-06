import { Disposable, ICommandService, Inject, toDisposable } from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import type { IPdfjsAssetsConfig } from '@yudaocode/univer-pdfs';
import { PDF_ICON_MAP } from '../icons/pdf-icons';
import {
  AdjustPdfZoomOperation,
  InsertPdfPresetElementOperation,
  openPdfInspectorSidebar,
  OpenPdfCompareModalOperation,
  OpenPdfPreviewOperation,
  OpenPdfSplitModalOperation,
  PDF_INSPECTOR_COMPONENT_KEY,
  PdfSetZoomRatioOperation,
  PrintPdfOperation,
  SavePdfToHostOperation,
  SelectActivePdfPageOperation,
  SetPdfInkColorOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfCalibrationGridOperation,
  TogglePdfFindReplaceOperation,
  TogglePdfGridOperation,
  TogglePdfInspectorOperation,
  TogglePdfMarginsOperation,
  TogglePdfRulerOperation,
  TogglePdfSnapOperation,
  UpdatePdfUIFeaturesOperation,
  UploadBasePdfOperation,
} from '../operations/pdf-ui.operation';
import type { IPdfIoModalConfig, IUniverPdfsUIFeatures } from '../services/pdfs-ui-feature.service';
import { PdfCanvasView } from '../views/canvas/PdfCanvasView';
import { PdfStatusBar } from '../views/footer/PdfStatusBar';
import { PdfInspectorPanel } from '../views/inspector/PdfInspectorPanel';
import { PdfLeftSidebar } from '../views/left-sidebar/PdfLeftSidebar';
import { PdfCompareModal } from '../views/preview/PdfCompareModal';
import { PdfPreviewModal } from '../views/preview/PdfPreviewModal';
import { PdfSplitExtractModal } from '../views/preview/PdfSplitExtractModal';
import { pdfsMenuSchema, pdfsRootMenuExtension } from './menu.schema';

export interface IUniverPdfsUIEditorConfig {
  /** When `false`, mounts the PDF workspace in read-only viewer mode (default `true`) */
  enabled?: boolean;
}

export interface IUniverPdfsUIConfig {
  /** Whether to open the right inspector sidebar by default when the editor loads */
  defaultOpenInspector?: boolean;
  /** Controls interactive editing vs read-only viewer mode (`{ enabled: false }`) */
  editor?: IUniverPdfsUIEditorConfig;
  /** Optional browser Worker or URL for off-thread PDF thumbnail generation */
  thumbnailWorkerURL?: string | URL | Worker;
  /** Optional `pdfjs-dist` worker, CMap, and standard font asset configuration */
  pdfjsAssets?: IPdfjsAssetsConfig;
  /**
   * Optional enterprise report, print-overlay, and granular UI capability flags.
   */
  features?: IUniverPdfsUIFeatures;
  /**
   * Optional compact IO / Preview modal configuration (`tabs`, `defaultTab`, `showPipelineBadge`).
   */
  ioModal?: IPdfIoModalConfig;
}

export class PdfsUIController extends Disposable {
  private _openInspectorTimer: ReturnType<typeof setTimeout> | null = null;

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

    const editorEnabled = this._config.editor?.enabled !== false;

    this._initIcons();
    if (editorEnabled) {
      this._initComponents();
    }
    this._initOperations();
    if (editorEnabled) {
      this._initMenus();
    }
    this._initWorkbenchParts(editorEnabled);
    if (this._config.defaultOpenInspector && editorEnabled) {
      this._openInspectorTimer = setTimeout(() => {
        this._openInspectorTimer = null;
        if (!this._disposed) {
          openPdfInspectorSidebar(this._sidebarService);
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
      TogglePdfFindReplaceOperation,
      OpenPdfPreviewOperation,
      OpenPdfSplitModalOperation,
      OpenPdfCompareModalOperation,
      UploadBasePdfOperation,
      SavePdfToHostOperation,
      PrintPdfOperation,
      SetPdfInteractionModeOperation,
      SelectActivePdfPageOperation,
      SetPdfInkColorOperation,
      InsertPdfPresetElementOperation,
      TogglePdfRulerOperation,
      TogglePdfGridOperation,
      TogglePdfCalibrationGridOperation,
      TogglePdfMarginsOperation,
      TogglePdfSnapOperation,
      SwitchPdfDisplayUnitOperation,
      AdjustPdfZoomOperation,
      PdfSetZoomRatioOperation,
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

  private _initWorkbenchParts(editorEnabled = true): void {
    if (editorEnabled) {
      this.disposeWithMe(
        this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () => PdfLeftSidebar)
      );
    }
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.CONTENT, () => PdfCanvasView)
    );
    if (editorEnabled) {
      this.disposeWithMe(
        this._uiPartsService.registerComponent(BuiltInUIPart.FOOTER, () => PdfStatusBar)
      );
    }
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => PdfPreviewModal)
    );
    if (editorEnabled) {
      this.disposeWithMe(
        this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => PdfSplitExtractModal)
      );
      this.disposeWithMe(
        this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => PdfCompareModal)
      );
    }
  }
}
