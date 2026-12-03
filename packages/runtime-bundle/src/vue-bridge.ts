import type {
  DesignerMode,
  DesignerType,
  HostImportReturn,
  IDesignerHandle,
  IHostDatasetDefinition,
  IHostDictDefinition,
  IMountDesignerOptions,
  PlaceholderSyntax,
  SheetCellMetaLayout,
  SheetImplicitExpand,
  UniverSupportedLocale,
  UniverThemePreset,
} from './types';
import { mountDesigner } from './index';

export interface IVueUniverBridgeProps<TSnapshot = unknown> {
  type: DesignerType;
  mode?: DesignerMode;
  readOnly?: boolean;
  snapshot?: TSnapshot;
  datasets?: IHostDatasetDefinition[];
  dicts?: IHostDictDefinition[];
  cellMetaLayout?: SheetCellMetaLayout;
  placeholderSyntax?: PlaceholderSyntax;
  implicitExpand?: SheetImplicitExpand;
  defaultIoTarget?: 'auto' | 'browser' | 'server';
  browserFormats?: { import?: string[]; export?: string[] } | boolean;
  serverFormats?: { import?: string[]; export?: string[] };
  theme?: UniverThemePreset;
  darkMode?: boolean;
  locale?: UniverSupportedLocale;
}

export interface IVueDesignerController<TSnapshot = unknown> {
  mount(container: HTMLElement, props: IVueUniverBridgeProps<TSnapshot>): Promise<IDesignerHandle<TSnapshot>>;
  updateMode(mode: DesignerMode): Promise<void>;
  updateSnapshot(snapshot: TSnapshot): Promise<void>;
  updateDatasets?(datasets: IHostDatasetDefinition[]): void;
  getHandle(): IDesignerHandle<TSnapshot> | null;
  unmount(): void;
}

/**
 * Framework-agnostic lifecycle controller designed for `UniverSheet.vue`, `UniverDoc.vue`,
 * and `UniverPdf.vue` across `yudao-ui-admin-vue3` (Element Plus) and all 5 `yudao-ui-admin-vben`
 * sub-applications (`web-antd`, `web-antdv-next`, `web-ele`, `web-naive`, `web-tdesign`).
 *
 * Keeps React 18/19 isolated inside the `@yudaocode/univer-runtime-bundle` chunk with zero `vue` runtime coupling.
 */
export function createVueDesignerController<TSnapshot = unknown>(callbacks?: {
  onSave?: (snapshot: TSnapshot) => Promise<void> | void;
  onImport?: (
    file: File,
    target?: 'auto' | 'browser' | 'server'
  ) => Promise<HostImportReturn<TSnapshot>>;
  onExport?: (params: {
    format: string;
    snapshot: TSnapshot;
    target?: 'auto' | 'browser' | 'server';
  }) => Promise<Uint8Array | ArrayBuffer | Blob | string | void>;
  renderChart?: (container: HTMLElement, chartConfig: Record<string, unknown>) => (() => void) | void;
}): IVueDesignerController<TSnapshot> {
  let activeHandle: IDesignerHandle<TSnapshot> | null = null;
  let mountSeq = 0;

  return {
    async mount(container, props) {
      const seq = ++mountSeq;
      if (activeHandle) {
        activeHandle.dispose();
        activeHandle = null;
      }
      const mountOpts = {
        type: props.type,
        mode: props.mode ?? 'workbench',
        readOnly: props.readOnly,
        snapshot: props.snapshot as any,
        datasets: props.datasets,
        dicts: props.dicts,
        cellMetaLayout: props.cellMetaLayout,
        placeholderSyntax: props.placeholderSyntax,
        implicitExpand: props.implicitExpand,
        defaultIoTarget: props.defaultIoTarget,
        browserFormats: props.browserFormats,
        serverFormats: props.serverFormats,
        theme: props.theme,
        darkMode: props.darkMode,
        locale: props.locale,
        onSave: callbacks?.onSave as any,
        onImport: callbacks?.onImport as any,
        onExport: callbacks?.onExport as any,
        renderChart: callbacks?.renderChart,
      } as IMountDesignerOptions;

      const handle = (await mountDesigner(container, mountOpts)) as IDesignerHandle<TSnapshot>;
      if (seq !== mountSeq) {
        handle.dispose();
        return handle;
      }
      activeHandle = handle;
      return activeHandle;
    },
    async updateMode(mode) {
      if (activeHandle) {
        await activeHandle.setMode(mode);
      }
    },
    async updateSnapshot(snapshot) {
      if (activeHandle) {
        await activeHandle.loadSnapshot(snapshot);
      }
    },
    updateDatasets(datasets) {
      activeHandle?.setDatasets?.(datasets);
    },
    getHandle() {
      return activeHandle;
    },
    unmount() {
      mountSeq++;
      if (activeHandle) {
        activeHandle.dispose();
        activeHandle = null;
      }
    },
  };
}
