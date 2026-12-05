import type {
  IUniverSheetsUIFeatures,
  SheetModalTabMode,
} from '../services/sheets-ui-feature.service';

export const SHEETS_EXT_UI_PLUGIN_CONFIG_KEY = 'yudao-sheets-ext-ui.config';

export interface ISheetIoModalConfig {
  /** Allowed tabs rendered in the IO modal (e.g. `['import']` or `['export']` for compact single-purpose mode) */
  tabs?: SheetModalTabMode[];
  /** Default tab activated when the IO modal opens without an explicit tab parameter */
  defaultTab?: SheetModalTabMode;
  /** Show internal IO adapter pipeline badge in the modal header (`true` by default; `false` hides it) */
  showPipelineBadge?: boolean;
}

export interface IUniverSheetsExtUIConfig {
  /** Whether to open the right inspector sidebar on startup when report features are enabled */
  defaultOpenInspector?: boolean;
  /** On-demand enterprise dataset expansion & print features (all `false` by default) */
  features?: IUniverSheetsUIFeatures;
  /** Optional IO modal compact mode, allowed tabs & pipeline badge visibility */
  ioModal?: ISheetIoModalConfig;
}

/** Alias for `IUniverSheetsExtUIConfig` */
export type IUniverSheetsUIConfig = IUniverSheetsExtUIConfig;

export const defaultPluginConfig: IUniverSheetsExtUIConfig = {};
