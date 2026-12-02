import { Disposable, ICommandService, Inject, Injector } from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import { ISheetTemplateService } from '@yudaocode/univer-sheets';
import { SHEET_EXT_ICON_MAP } from '../icons/sheet-icons';
import {
  FillSheetSampleDatasetOperation,
  ImportSheetFileOperation,
  openSheetInspectorSidebar,
  OpenSheetModalOperation,
  SHEET_INSPECTOR_COMPONENT_KEY,
  ToggleSheetInspectorOperation,
  UpdateSheetsUIFeaturesOperation,
} from '../operations/sheets-ui.operation';
import {
  ISheetsUIFeatureService,
  type IUniverSheetsUIFeatures,
} from '../services/sheets-ui-feature.service';
import { SheetInspectorPanel } from '../views/inspector/SheetInspectorPanel';
import { SheetLeftSidebar } from '../views/left-sidebar/SheetLeftSidebar';
import { SheetPreviewAndIoModal } from '../views/modal/SheetPreviewAndIoModal';
import { SheetRichOverlayHost } from '../views/overlay/SheetRichOverlayHost';
import { yudaoSheetsMenuSchema } from './menu.schema';

export interface IUniverSheetsExtUIConfig {
  /** Whether to open the right inspector sidebar on startup when report features are enabled */
  defaultOpenInspector?: boolean;
  /** On-demand enterprise dataset expansion & print features (all `false` by default) */
  features?: IUniverSheetsUIFeatures;
}

export class SheetsExtUIController extends Disposable {
  constructor(
    private readonly _config: Partial<IUniverSheetsExtUIConfig>,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IMenuManagerService private readonly _menuManagerService: IMenuManagerService,
    @IUIPartsService private readonly _uiPartsService: IUIPartsService,
    @ISidebarService private readonly _sidebarService: ISidebarService,
    @ISheetTemplateService private readonly _templateService: ISheetTemplateService,
    @Inject(ComponentManager) private readonly _componentManager: ComponentManager,
    @Inject(IconManager) private readonly _iconManager: IconManager
  ) {
    super();

    this._templateService.setDatasetMarkersEnabled(Boolean(this._config.features?.datasetBinding));

    this._initIcons();
    this._initComponents();
    this._initOperations();
    this._initMenus();
    this._initWorkbenchParts();

    if (this._templateService.printDialogState$) {
      const printSub = this._templateService.printDialogState$.subscribe((state) => {
        if (!state) return;
        const featureService = this._injector.get(ISheetsUIFeatureService);
        if (state.open) {
          featureService.openModal('print');
        } else if (featureService.isModalOpen() && featureService.getModalTab() === 'print') {
          featureService.closeModal();
        }
      });
      this.disposeWithMe({ dispose: () => printSub.unsubscribe() });
    }

    if (
      this._config.defaultOpenInspector &&
      (this._config.features?.datasetBinding || this._config.features?.printTemplate)
    ) {
      let disposed = false;
      const timer = setTimeout(() => {
        if (!disposed) {
          openSheetInspectorSidebar(this._sidebarService);
        }
      }, 120);
      this.disposeWithMe({
        dispose: () => {
          disposed = true;
          clearTimeout(timer);
        },
      });
    }
  }

  private _initIcons(): void {
    this.disposeWithMe(this._iconManager.register(SHEET_EXT_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(SHEET_INSPECTOR_COMPONENT_KEY, SheetInspectorPanel)
    );
  }

  private _initOperations(): void {
    const ops = [
      ToggleSheetInspectorOperation,
      OpenSheetModalOperation,
      ImportSheetFileOperation,
      FillSheetSampleDatasetOperation,
      UpdateSheetsUIFeaturesOperation,
    ];
    for (const op of ops) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initMenus(): void {
    this._menuManagerService.mergeMenu(yudaoSheetsMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () =>
        connectInjector(SheetLeftSidebar, this._injector)
      )
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () =>
        connectInjector(SheetPreviewAndIoModal, this._injector)
      )
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () =>
        connectInjector(SheetRichOverlayHost, this._injector)
      )
    );
  }
}
