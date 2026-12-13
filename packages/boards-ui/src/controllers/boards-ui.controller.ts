import { Disposable, ICommandService, Inject, toDisposable } from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import { BOARD_ICON_MAP } from '../icons/board-icons';
import {
  BOARD_INSPECTOR_COMPONENT_KEY,
  ExportBoardFileOperation,
  ExportBoardImageOperation,
  FitBoardToScreenOperation,
  InsertBoardContainerOperation,
  InsertBoardSwimlaneOperation,
  OpenBoardDocImportModalOperation,
  openBoardInspectorSidebar,
  OpenBoardMermaidModalOperation,
  OpenBoardPrintModalOperation,
  OpenBoardResourceModalOperation,
  OpenBoardVotingModalOperation,
  PrintBoardOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  ToggleBoardInspectorOperation,
} from '../operations/board-ui.operation';
import { BoardsInfiniteCanvas } from '../views/canvas/BoardsInfiniteCanvas';
import { BoardsStatusBar } from '../views/footer/BoardsStatusBar';
import { BoardsInspectorPanel } from '../views/inspector/BoardsInspectorPanel';
import { BoardsLeftSidebar } from '../views/left-sidebar/BoardsLeftSidebar';
import { BoardsModalsHost } from '../views/modals/BoardsModalsHost';
import { boardsMenuSchema, boardsRootMenuExtension } from './menu.schema';

export interface IUniverBoardsUIConfig {
  /** Automatically open the right inspector sidebar when mounted */
  defaultOpenInspector?: boolean;
  /** Optional Pro-compatible workbench layout options */
  workbench?: Record<string, unknown>;
  /** Optional Pro-compatible interaction options */
  interaction?: Record<string, unknown>;
  /** Initial interaction mode */
  interactionMode?: 'editing' | 'viewing';
  /** Whether canvas grid is initially visible */
  gridVisible?: boolean;
  /** Whether toolbar is shown */
  toolbar?: boolean;
}

export class BoardsUIController extends Disposable {
  private _inspectorTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(
    private readonly _config: Partial<IUniverBoardsUIConfig>,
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
      this._inspectorTimer = setTimeout(() => {
        this._inspectorTimer = null;
        if (!this._disposed) {
          openBoardInspectorSidebar(this._sidebarService);
        }
      }, 100);
      this.disposeWithMe(
        toDisposable(() => {
          if (this._inspectorTimer !== null) {
            clearTimeout(this._inspectorTimer);
            this._inspectorTimer = null;
          }
        })
      );
    }
  }

  private _initIcons(): void {
    this.disposeWithMe(this._iconManager.register(BOARD_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(BOARD_INSPECTOR_COMPONENT_KEY, BoardsInspectorPanel)
    );
  }

  private _initOperations(): void {
    const ops = [
      ToggleBoardInspectorOperation,
      OpenBoardMermaidModalOperation,
      OpenBoardVotingModalOperation,
      OpenBoardDocImportModalOperation,
      OpenBoardResourceModalOperation,
      OpenBoardPrintModalOperation,
      SetBoardToolOperation,
      InsertBoardContainerOperation,
      InsertBoardSwimlaneOperation,
      StartBoardPresentationOperation,
      FitBoardToScreenOperation,
      ExportBoardFileOperation,
      PrintBoardOperation,
      ExportBoardImageOperation,
    ];
    for (const op of ops) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initMenus(): void {
    this._menuManagerService.appendRootMenu(boardsRootMenuExtension);
    this._menuManagerService.mergeMenu(boardsMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () => BoardsLeftSidebar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.CONTENT, () => BoardsInfiniteCanvas)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.FOOTER, () => BoardsStatusBar)
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () => BoardsModalsHost)
    );
  }
}
