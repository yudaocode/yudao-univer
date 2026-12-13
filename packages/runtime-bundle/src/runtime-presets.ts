import type { Plugin, PluginCtor, Univer } from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { IRenderManagerService } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import { UniverDocsExtPlugin } from '@yudaocode/univer-docs';
import '@yudaocode/univer-docs/facade';
import { UniverSheetsExtPlugin } from '@yudaocode/univer-sheets';
import '@yudaocode/univer-sheets/facade';
import { UniverNetworkPlugin } from './collab-and-automation';
import { UniverChartEmbedPlugin, UniverResourcesPlugin } from './resource-catalog';
import {
  buildPresetDescriptor,
  type IUniverDocsAdvancedPresetConfig,
  type IUniverDocsCollaborationPresetConfig,
  type IUniverRuntimePresetResult,
  type IUniverSheetsAdvancedPresetConfig,
  type IUniverSheetsCollaborationPresetConfig,
} from './runtime-facade';

export function UniverSheetsAdvancedPreset(
  config: IUniverSheetsAdvancedPresetConfig = {}
): IUniverRuntimePresetResult<
  Required<Omit<IUniverSheetsAdvancedPresetConfig, 'workerURL'>> & {
    workerURL?: string | Worker;
  }
> {
  const resolved = {
    ...(config.workerURL !== undefined ? { workerURL: config.workerURL } : {}),
    enforceWatermark: config.enforceWatermark ?? false,
    maxMemberWindowSize: config.maxMemberWindowSize ?? 1000,
    enableExchange: config.enableExchange ?? true,
  };
  const plugins: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]> = [
    UniverFormulaEnginePlugin,
    UniverSheetsPlugin,
    UniverSheetsExtPlugin,
    UniverNetworkPlugin,
    UniverResourcesPlugin,
    UniverChartEmbedPlugin,
  ];
  return buildPresetDescriptor(
    'UniverSheetsAdvancedPreset',
    plugins,
    resolved,
    (univer: Univer) => {
      if (resolved.enforceWatermark && univer.__getInjector().has(IRenderManagerService)) {
        try {
          univer.registerPlugin(UniverWatermarkPlugin);
        } catch {
          // Already registered or headless environment
        }
      }
    }
  );
}

export function UniverDocsAdvancedPreset(
  config: IUniverDocsAdvancedPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverDocsAdvancedPresetConfig>> {
  const resolved: Required<IUniverDocsAdvancedPresetConfig> = {
    enablePrint: config.enablePrint ?? true,
    enableFootnotes: config.enableFootnotes ?? true,
    enableFormula: config.enableFormula ?? true,
    enableExchange: config.enableExchange ?? true,
  };
  const plugins: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]> = [
    UniverDocsPlugin,
    UniverDocsExtPlugin,
    UniverNetworkPlugin,
    UniverResourcesPlugin,
    UniverChartEmbedPlugin,
  ];
  return buildPresetDescriptor('UniverDocsAdvancedPreset', plugins, resolved);
}

export function UniverSheetsCollaborationPreset(
  config: IUniverSheetsCollaborationPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverSheetsCollaborationPresetConfig>> {
  const resolved: Required<IUniverSheetsCollaborationPresetConfig> = {
    enableDefaultConflictUI: config.enableDefaultConflictUI ?? true,
    offlineEditing: config.offlineEditing ?? true,
    singleActiveInstanceLock: config.singleActiveInstanceLock ?? true,
    enableHistoryUI: config.enableHistoryUI ?? true,
  };
  return buildPresetDescriptor(
    'UniverSheetsCollaborationPreset',
    [UniverFormulaEnginePlugin, UniverSheetsPlugin, UniverSheetsExtPlugin, UniverNetworkPlugin, UniverResourcesPlugin],
    resolved,
    (univer: Univer) => {
      (univer as unknown as { __yudaoCollabPresetConfig?: unknown }).__yudaoCollabPresetConfig =
        resolved;
    }
  );
}

export function UniverDocsCollaborationPreset(
  config: IUniverDocsCollaborationPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverDocsCollaborationPresetConfig>> {
  const resolved: Required<IUniverDocsCollaborationPresetConfig> = {
    enableDefaultConflictUI: config.enableDefaultConflictUI ?? true,
    enableHistoryUI: config.enableHistoryUI ?? true,
  };
  return buildPresetDescriptor(
    'UniverDocsCollaborationPreset',
    [UniverDocsPlugin, UniverDocsExtPlugin, UniverNetworkPlugin, UniverResourcesPlugin],
    resolved,
    (univer: Univer) => {
      (univer as unknown as { __yudaoCollabPresetConfig?: unknown }).__yudaoCollabPresetConfig =
        resolved;
    }
  );
}
