import {
  Disposable,
  ICommandService,
  Inject,
  IUniverInstanceService,
  toDisposable,
  UniverInstanceType,
} from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import {
  type BaseUnitModel,
  type IBasePeopleOption,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
} from '@yudaocode/univer-bases';
import { BASE_ICON_MAP } from '../icons/base-icons';
import {
  BASE_INSPECTOR_COMPONENT_KEY,
  LoadBasePresetOperation,
  OpenBaseModalOperation,
  openBaseInspectorSidebar,
  SwitchBaseViewTypeOperation,
  ToggleBaseInspectorOperation,
} from '../operations/base-ui.operation';
import { BasesMainView } from '../views/BasesMainView';
import { BasesStatusBar } from '../views/footer/BasesStatusBar';
import { BasesInspectorPanel } from '../views/inspector/BasesInspectorPanel';
import { BasesLeftSidebar } from '../views/left-sidebar/BasesLeftSidebar';
import { BasesModalsHost } from '../views/modals/BasesModalsHost';
import { basesMenuSchema } from './menu.schema';

export interface IUniverBasesUIConfig {
  /** Whether to open the right schema inspector sidebar automatically on startup */
  defaultOpenInspector?: boolean;
  /** Disable interactive editing across Bases UI */
  disableEdit?: boolean;
  /** Optional initial active table / view on startup */
  initialState?: {
    tableId?: string;
    viewId?: string;
  };
  /** Workbench chrome visibility configuration */
  workbench?: {
    header?: boolean;
    leftSidebar?: boolean;
    footer?: boolean;
  };
  /** Optional attachment upload configuration */
  attachment?: {
    maxFileSize?: number;
    accept?: string[];
  };
  /** Configured selectable Person options */
  personOptions?: IBasePeopleOption[];
  /** Configured selectable Group options */
  groupOptions?: IBasePeopleOption[];
}

export class BasesUIController extends Disposable {
  private _openInspectorTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(
    private readonly _config: Partial<IUniverBasesUIConfig>,
    @ICommandService private readonly _commandService: ICommandService,
    @IUniverInstanceService private readonly _instanceService: IUniverInstanceService,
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

    if (this._config.initialState?.tableId || this._config.initialState?.viewId) {
      const sub = this._instanceService
        .getCurrentTypeOfUnit$<BaseUnitModel>(UniverInstanceType.UNIVER_BASE)
        .subscribe((unit) => {
          if (!unit) return;
          if (this._config.initialState?.tableId) {
            this._commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
              unitId: unit.getUnitId(),
              tableId: this._config.initialState.tableId,
              viewId: this._config.initialState.viewId,
            });
          } else if (this._config.initialState?.viewId) {
            this._commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
              unitId: unit.getUnitId(),
              viewId: this._config.initialState.viewId,
            });
          }
          sub.unsubscribe();
        });
      this.disposeWithMe(toDisposable(() => sub.unsubscribe()));
    }

    if (this._config.defaultOpenInspector) {
      this._openInspectorTimer = setTimeout(() => {
        this._openInspectorTimer = null;
        if (!this._disposed) {
          openBaseInspectorSidebar(this._sidebarService);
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
    this.disposeWithMe(this._iconManager.register(BASE_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(BASE_INSPECTOR_COMPONENT_KEY, BasesInspectorPanel)
    );
  }

  private _initOperations(): void {
    const operations = [
      ToggleBaseInspectorOperation,
      OpenBaseModalOperation,
      SwitchBaseViewTypeOperation,
      LoadBasePresetOperation,
    ];
    for (const op of operations) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initMenus(): void {
    this._menuManagerService.mergeMenu(basesMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () => BasesLeftSidebar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.CONTENT, () => BasesMainView)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.FOOTER, () => BasesStatusBar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => BasesModalsHost)
    );
  }
}
