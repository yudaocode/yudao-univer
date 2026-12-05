import { generateRandomId, LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import {
  type BaseIoFormat,
  createDefaultBaseUnitData,
  createSampleCrmBaseData,
  createSampleProjectBaseData,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  type IBaseIoAdapter,
  type IBaseUnitData,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  UniverBasesPlugin,
} from '@yudaocode/univer-bases';
import { LoadBasePresetOperation, UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import BasesUIZhCN from '@yudaocode/univer-bases-ui/locale/zh-CN';

import '@yudaocode/univer-bases/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-bases-ui/lib/index.css';

function createMockSpringBootBaseIoAdapter(): IBaseIoAdapter {
  return {
    name: 'yudao-spring-boot-bases',
    importBase: async (source, format: BaseIoFormat, options) => {
      const byteSize =
        typeof source === 'string' ? new TextEncoder().encode(source).byteLength : source.byteLength;
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Bases 后端导入钩子] POST /admin-api/infra/bases/import?format=${format} -> ${options?.name ?? '多维表格数据'} (${Math.max(1, Math.round(byteSize / 1024))} KB)`,
        },
        '*'
      );

      if (format === 'xlsx') {
        const bytes = typeof source === 'string' ? new TextEncoder().encode(source) : source;
        return importXlsxBytesToBase(bytes, options);
      }
      if (format === 'json') {
        const text = typeof source === 'string' ? source : new TextDecoder('utf-8').decode(source);
        const parsed = JSON.parse(text) as Partial<IBaseUnitData>;
        return createDefaultBaseUnitData({
          ...parsed,
          ...(options?.id ? { id: options.id } : {}),
          ...(options?.name ? { name: options.name } : {}),
        });
      }

      const text = typeof source === 'string' ? source : new TextDecoder('utf-8').decode(source);
      const delimiter = format === 'tsv' ? '\t' : ',';
      const table = importCsvToBaseTable(text, {
        tableName: options?.name || '导入数据表',
        delimiter,
      });
      return createDefaultBaseUnitData({
        id: options?.id || `base-${generateRandomId(6)}`,
        name: options?.name || table.name,
        activeTableId: table.id,
        activeViewId: table.activeViewId,
        tableOrder: [table.id],
        tables: { [table.id]: table },
      });
    },
    exportBase: async (snapshot: IBaseUnitData, format: BaseIoFormat, options) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Bases 后端导出钩子] POST /admin-api/infra/bases/export?format=${format} -> unit=${snapshot.id} (${snapshot.tableOrder.length} 张数据表)`,
        },
        '*'
      );

      if (format === 'xlsx') {
        return exportBaseToXlsxBytes(
          snapshot,
          options?.tableId ? { tableIds: [options.tableId] } : undefined
        );
      }
      if (format === 'json') {
        return JSON.stringify(snapshot, null, 2);
      }
      return exportBaseTableToCsv(snapshot, options?.tableId, {
        delimiter: format === 'tsv' ? '\t' : ',',
      });
    },
    onSave: async (snapshot: IBaseUnitData) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Bases 后端保存钩子] PUT /admin-api/infra/bases/${snapshot.id} -> "${snapshot.name}" 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapBases(container: HTMLElement): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  const ioMode = params.get('io') === 'backend' ? 'backend' : 'frontend';

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BasesUIZhCN),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, {
    container,
  });
  univer.registerPlugin(UniverBasesPlugin, {
    io: ioMode === 'backend' ? createMockSpringBootBaseIoAdapter() : undefined,
  });
  univer.registerPlugin(UniverBasesUIPlugin, {
    defaultOpenInspector: true,
  });

  const univerAPI = FUniver.newAPI(univer);
  const initialData =
    preset === 'crm'
      ? createSampleCrmBaseData()
      : preset === 'pure'
        ? createDefaultBaseUnitData()
        : createSampleProjectBaseData();
  const base = univerAPI.createBase(initialData);

  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_BASE_SET_PRESET') {
      if (data.preset === 'pure') {
        base.loadSnapshot(createDefaultBaseUnitData({ id: base.getId() }));
      } else {
        univerAPI.syncExecuteCommand(LoadBasePresetOperation.id, {
          preset: data.preset === 'crm' ? 'crm' : 'project',
        });
      }
    } else if (data.type === 'UNIVER_BASE_SET_IO_MODE') {
      if (data.ioMode === 'backend') {
        univerAPI.setBaseIoAdapter(createMockSpringBootBaseIoAdapter());
      } else {
        univerAPI.setBaseIoAdapter({ name: 'frontend-default' });
      }
    }
  });

  Object.assign(window, { univer, univerAPI, base });
}
