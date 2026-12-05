import {
  Disposable,
  ICommandService,
  Inject,
  Injector,
  LocaleService,
  LocaleType,
  Optional,
} from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  IShortcutService,
  ISidebarService,
  IUIPartsService,
  KeyCode,
  MetaKeys,
} from '@univerjs/ui';
import React from 'react';
import { DOC_EXT_ICON_MAP } from '../icons/doc-icons';
import enUS from '../locale/en-US';
import zhCN from '../locale/zh-CN';
import {
  DOC_INSPECTOR_COMPONENT_KEY,
  FillDocSampleDatasetOperation,
  ImportDocFileOperation,
  openDocInspectorSidebar,
  OpenDocModalOperation,
  PrintDocOperation,
  QuickInsertDocSdtOperation,
  ToggleDocInspectorOperation,
  UpdateDocsUIFeaturesOperation,
} from '../operations/docs-ui.operation';
import type {
  IDocIoModalConfig,
  IUniverDocsUIFeatures,
} from '../services/docs-ui-feature.service';
import { DocInspectorPanel } from '../views/inspector/DocInspectorPanel';
import { DocCanvasEnhancementsHost } from '../views/enhancements/DocCanvasEnhancementsHost';
import { DocLeftSidebar } from '../views/left-sidebar/DocLeftSidebar';
import { DocPreviewAndIoModal } from '../views/modal/DocPreviewAndIoModal';
import { DocSdtCanvasPopupHost } from '../views/popup/DocSdtCanvasPopupHost';
import { yudaoDocsMenuSchema } from './menu.schema';

export interface IUniverDocsExtUIConfig {
  /** Whether to open the right SDT inspector sidebar on startup when `sdtControls` is enabled */
  defaultOpenInspector?: boolean;
  /** On-demand enterprise structured form & dataset features (all `false` by default) */
  features?: IUniverDocsUIFeatures;
  /** Optional IO modal compact mode configuration (visible tabs, defaultTab, pipeline badge visibility) */
  ioModal?: IDocIoModalConfig;
}

const DocsExtGlobalHost: React.FC = () =>
  React.createElement(
    React.Fragment,
    null,
    React.createElement(DocSdtCanvasPopupHost),
    React.createElement(DocCanvasEnhancementsHost),
    React.createElement(DocPreviewAndIoModal)
  );

export class DocsExtUIController extends Disposable {
  constructor(
    private readonly _config: Partial<IUniverDocsExtUIConfig>,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IMenuManagerService private readonly _menuManagerService: IMenuManagerService,
    @IUIPartsService private readonly _uiPartsService: IUIPartsService,
    @ISidebarService private readonly _sidebarService: ISidebarService,
    @Inject(ComponentManager) private readonly _componentManager: ComponentManager,
    @Inject(IconManager) private readonly _iconManager: IconManager,
    @Optional(LocaleService) private readonly _localeService?: LocaleService,
    @Optional(IShortcutService) private readonly _shortcutService?: IShortcutService
  ) {
    super();

    this._initLocales();
    this._initIcons();
    this._initComponents();
    this._initOperations();
    this._initShortcuts();
    this._initMenus();
    this._initWorkbenchParts();

    if (this._config.defaultOpenInspector && this._config.features?.sdtControls) {
      let disposed = false;
      const timer = setTimeout(() => {
        if (!disposed) {
          openDocInspectorSidebar(this._sidebarService);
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

  private _initLocales(): void {
    if (!this._localeService) return;
    const probe = this._localeService.t('yudaoDocs.ribbon.printDoc');
    if (probe === 'yudaoDocs.ribbon.printDoc') {
      this._localeService.load({
        [LocaleType.ZH_CN]: zhCN,
        [LocaleType.EN_US]: enUS,
      });
    }
  }

  private _initIcons(): void {
    this.disposeWithMe(this._iconManager.register(DOC_EXT_ICON_MAP));
  }

  private _initComponents(): void {
    this.disposeWithMe(
      this._componentManager.register(DOC_INSPECTOR_COMPONENT_KEY, DocInspectorPanel)
    );
  }

  private _initOperations(): void {
    const operations = [
      ToggleDocInspectorOperation,
      OpenDocModalOperation,
      PrintDocOperation,
      ImportDocFileOperation,
      QuickInsertDocSdtOperation,
      FillDocSampleDatasetOperation,
      UpdateDocsUIFeaturesOperation,
    ];
    for (const op of operations) {
      this.disposeWithMe(this._commandService.registerCommand(op));
    }
  }

  private _initShortcuts(): void {
    if (!this._shortcutService) return;
    this.disposeWithMe(
      this._shortcutService.registerShortcut({
        id: PrintDocOperation.id,
        binding: KeyCode.P | MetaKeys.CTRL_COMMAND,
      })
    );
  }

  private _initMenus(): void {
    this._menuManagerService.mergeMenu(yudaoDocsMenuSchema);
  }

  private _initWorkbenchParts(): void {
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.LEFT_SIDEBAR, () =>
        connectInjector(DocLeftSidebar, this._injector)
      )
    );
    this.disposeWithMe(
      this._uiPartsService.registerComponent(BuiltInUIPart.GLOBAL, () =>
        connectInjector(DocsExtGlobalHost, this._injector)
      )
    );
  }
}
