import { CustomCommandExecutionError, ICommandService, type IDisposable, type Univer } from '@univerjs/core';
import type { IDocDatasetField, IDocDatasetGroup } from '@yudaocode/univer-docs';
import type { IPdfDatasetField, IPdfDatasetSchema } from '@yudaocode/univer-pdfs';
import type { ISheetDatasetField, ISheetDatasetGroup } from '@yudaocode/univer-sheets';

declare const __YUDAO_RUNTIME_VERSION__: string;

export const BROWSER_RUNTIME_VERSION: string =
  typeof __YUDAO_RUNTIME_VERSION__ !== 'undefined' ? __YUDAO_RUNTIME_VERSION__ : '1.6.214';

export const UNIVER_BASE_VERSION = '1.6.2';

export const EXTRA_CHINESE_FONTS = [
  '微软雅黑',
  '宋体',
  '黑体',
  '楷体',
  '仿宋',
  '新宋体',
  '华文新魏',
  '华文行楷',
  '华文隶书',
];

export interface IBlockedCommandRecord {
  commandId: string;
  reason: string;
  at: string;
}

export interface ICommandGuardOptions {
  blockedCommands?: Record<string, string>;
  commandGuard?: (
    commandInfo: { id: string; params?: unknown },
    context: { getSnapshot: () => unknown }
  ) => string | null | undefined;
  onBlocked?: (payload: { commandId: string; reason: string }) => void;
  getSnapshot?: () => unknown;
  isInternal?: () => boolean;
}

export function cloneSnapshot<T>(value: T): T {
  return value == null ? value : (JSON.parse(JSON.stringify(value)) as T);
}

/**
 * Writes the live template charts into a saved snapshot (`__templateMetadata.charts`).
 * Snapshots that never carried template metadata keep their shape while no chart exists.
 */
export function syncSavedTemplateCharts<T extends object>(saved: T, liveCharts: unknown[] | undefined): T {
  const snap = saved as Record<string, any>;
  const meta = snap.__templateMetadata;
  const hasMeta = Boolean(meta) && typeof meta === 'object';
  const charts = Array.isArray(liveCharts) ? liveCharts : [];
  if (hasMeta || charts.length > 0) {
    snap.__templateMetadata = { ...(hasMeta ? meta : {}), charts: cloneSnapshot(charts) };
  }
  return saved;
}

export function buildHiddenMenuConfig(
  hiddenMenus?: string[]
): Record<string, { hidden: true }> | undefined {
  if (!hiddenMenus || hiddenMenus.length === 0) return undefined;
  const out: Record<string, { hidden: true }> = {};
  for (const id of hiddenMenus) {
    if (id) out[id] = { hidden: true };
  }
  return out;
}

export function installCommandGuard(
  univer: Univer,
  options: ICommandGuardOptions
): { disposable: IDisposable; getBlocked: () => IBlockedCommandRecord[]; recordBlocked: (commandId: string, reason: string) => void } {
  const blocked: IBlockedCommandRecord[] = [];
  const recordBlocked = (commandId: string, reason: string) => {
    blocked.push({ commandId, reason, at: new Date().toISOString() });
    try {
      options.onBlocked?.({ commandId, reason });
    } catch (err) {
      console.warn('[yudao-univer/browser] onBlocked callback error:', err);
    }
  };

  if (!options.blockedCommands && !options.commandGuard) {
    return {
      disposable: { dispose: () => {} },
      getBlocked: () => blocked.slice(),
      recordBlocked,
    };
  }

  const commandService = univer.__getInjector().get(ICommandService);
  const disposable = commandService.beforeCommandExecuted((info) => {
    if (options.isInternal?.()) return;
    const staticReason = options.blockedCommands?.[info.id];
    const dynamicReason =
      staticReason ??
      options.commandGuard?.(
        { id: info.id, params: info.params },
        { getSnapshot: () => options.getSnapshot?.() }
      );
    if (!dynamicReason) return;
    recordBlocked(info.id, dynamicReason);
    throw new CustomCommandExecutionError(dynamicReason);
  });

  return {
    disposable,
    getBlocked: () => blocked.slice(),
    recordBlocked,
  };
}

export function registerExtraChineseFonts(univerAPI: { addFonts?: (fonts: Array<{ value: string; label: string }>) => void } | null | undefined): void {
  if (!univerAPI?.addFonts) return;
  for (const name of EXTRA_CHINESE_FONTS) {
    try {
      univerAPI.addFonts([{ value: name, label: name }]);
    } catch {
      // Ignore already-registered font names
    }
  }
}

export type HostDatasetInput = {
  id?: string;
  code?: string;
  name?: string;
  isList?: boolean;
  unavailable?: boolean;
  qualifyFieldKeys?: boolean;
  fields?: Array<
    | string
    | {
        key?: string;
        name?: string;
        label?: string;
        isListField?: boolean;
        kind?: string;
        type?: string;
        sampleValue?: unknown;
        options?: Array<{ displayText: string; value: string }>;
        columns?: Array<{ key: string; label: string; widthWeight?: number; align?: 'left' | 'center' | 'right' }>;
      }
  >;
};

/**
 * Normalizes either native `ISheetDatasetGroup[]` or host shorthand `{ code, name, fields: string[] }[]`
 * into `ISheetDatasetGroup[]`.
 */
export function normalizeHostDatasetsForSheets(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean; defaultIsList?: boolean }
): ISheetDatasetGroup[] {
  if (!datasets || datasets.length === 0) return [];
  const defaultIsList = options?.defaultIsList ?? true;
  return datasets.map((group, idx) => {
    const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
    const baseName =
      group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
    const displayName = group.unavailable
      ? `${baseName}（已停用或不可选）`
      : baseName;
    const isList = group.isList ?? defaultIsList;
    const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? Boolean(group.code && !group.id);
    const fields: ISheetDatasetField[] = group.unavailable
      ? []
      : (group.fields ?? [])
          .map((f) => {
            if (typeof f === 'string') {
              const trimmed = f.trim();
              if (!trimmed) return null;
              return {
                key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
                label: trimmed,
                isListField: isList,
              } as ISheetDatasetField;
            }
            const rawKey = String(f.key ?? f.name ?? '').trim();
            if (!rawKey) return null;
            return {
              key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
              label: String(f.label ?? rawKey),
              isListField: f.isListField ?? isList,
              ...(f.sampleValue !== undefined ? { sampleValue: f.sampleValue as string | number } : {}),
            } as ISheetDatasetField;
          })
          .filter((item): item is ISheetDatasetField => item !== null);
    return {
      id: code,
      name: displayName,
      isList,
      fields,
    };
  });
}

/**
 * Normalizes either native `IDocDatasetGroup[]` or host shorthand `{ code, name, fields }[]`.
 */
export function normalizeHostDatasetsForDocs(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean }
): IDocDatasetGroup[] {
  if (!datasets || datasets.length === 0) return [];
  return datasets.map((group, idx) => {
    const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
    const displayName =
      group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
    const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? Boolean(group.code && !group.id);
    const fields: IDocDatasetField[] = (group.fields ?? [])
      .map((f) => {
        if (typeof f === 'string') {
          const trimmed = f.trim();
          if (!trimmed) return null;
          return {
            key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
            label: trimmed,
            kind: 'text',
          } as IDocDatasetField;
        }
        const rawKey = String(f.key ?? f.name ?? '').trim();
        if (!rawKey) return null;
        return {
          key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
          label: String(f.label ?? rawKey),
          kind: (f.kind as IDocDatasetField['kind']) ?? 'text',
          ...(f.sampleValue !== undefined ? { sampleValue: String(f.sampleValue) } : {}),
          ...(f.options ? { options: cloneSnapshot(f.options) } : {}),
        } as IDocDatasetField;
      })
      .filter((item): item is IDocDatasetField => item !== null);
    return {
      id: code,
      name: displayName,
      isList: Boolean(group.isList),
      fields,
    };
  });
}

/**
 * Normalizes either native `IPdfDatasetSchema[]` or host shorthand `{ code, name, fields }[]`.
 */
export function normalizeHostDatasetsForPdf(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean }
): IPdfDatasetSchema[] {
  if (!datasets || datasets.length === 0) return [];
  return datasets
    .map((group, idx) => {
      const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
      if (!code) return null;
      const displayName =
        group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
      const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? true;
      const fields: IPdfDatasetField[] = (group.fields ?? [])
        .map((f) => {
          if (typeof f === 'string') {
            const trimmed = f.trim();
            if (!trimmed) return null;
            return {
              key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
              label: trimmed,
              type: 'text',
            } as IPdfDatasetField;
          }
          const rawKey = String(f.key ?? f.name ?? '').trim();
          if (!rawKey) return null;
          return {
            key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
            label: String(f.label ?? rawKey),
            type: (f.type as IPdfDatasetField['type']) ?? (f.columns?.length ? 'table' : 'text'),
            ...(f.sampleValue !== undefined ? { sampleValue: f.sampleValue } : {}),
            ...(f.columns ? { columns: cloneSnapshot(f.columns) } : {}),
          } as IPdfDatasetField;
        })
        .filter((item): item is IPdfDatasetField => item !== null);
      return {
        code,
        name: displayName,
        fields,
      } as IPdfDatasetSchema;
    })
    .filter((item): item is IPdfDatasetSchema => item !== null);
}
