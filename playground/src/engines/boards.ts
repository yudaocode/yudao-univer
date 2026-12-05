import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import {
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  type IBoardIoAdapter,
  IBoardIoService,
  IBoardSelectionService,
  UniverBoardsPlugin,
} from '@yudaocode/univer-boards';
import { UniverBoardsUIPlugin } from '@yudaocode/univer-boards-ui';
import BoardsUIZhCN from '@yudaocode/univer-boards-ui/locale/zh-CN';

import '@yudaocode/univer-boards/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-boards-ui/lib/index.css';

function createMockSpringBootBoardIoAdapter(): IBoardIoAdapter {
  return {
    name: 'yudao-spring-boot-boards',
    onSave: async (snapshot) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Boards 后端保存钩子] PUT /admin-api/infra/boards/${snapshot.id} -> "${snapshot.name}" (${snapshot.elementOrder.length} 个图元) 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapBoards(container: HTMLElement): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  let activeIoMode: 'frontend' | 'backend' =
    params.get('io') === 'backend' ? 'backend' : 'frontend';

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BoardsUIZhCN),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, {
    container,
  });
  univer.registerPlugin(UniverBoardsPlugin, {
    io: activeIoMode === 'backend' ? createMockSpringBootBoardIoAdapter() : undefined,
  });
  univer.registerPlugin(UniverBoardsUIPlugin, {
    defaultOpenInspector: true,
  });

  const univerAPI = FUniver.newAPI(univer);
  const initialData =
    preset === 'pure' ? createDefaultBoardUnitData() : createSampleArchitectureBoardData();
  const board = univerAPI.createBoard(initialData);

  const ioService = univer.__getInjector().get(IBoardIoService);
  ioService.exported$.subscribe((evt) => {
    if (activeIoMode !== 'backend') return;
    window.parent?.postMessage(
      {
        type: 'YUDAO_IO_LOG',
        message: `[Boards 后端导出钩子] POST /admin-api/infra/boards/export?format=${evt.format} -> unit=${evt.unitId} (${Math.max(1, Math.round(evt.byteLength / 1024))} KB)`,
      },
      '*'
    );
  });

  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_BOARD_SET_PRESET') {
      const nextSnapshot =
        data.preset === 'pure'
          ? createDefaultBoardUnitData({ id: board.getId(), name: '空白协作白板' })
          : createSampleArchitectureBoardData({ id: board.getId() });
      const selService = univer.__getInjector().get(IBoardSelectionService);
      selService.clearSelection();
      selService.setEditingElement(null);
      board.replaceSnapshot(nextSnapshot);
      board.setViewport(nextSnapshot.viewport);
    } else if (data.type === 'UNIVER_BOARD_SET_IO_MODE') {
      activeIoMode = data.ioMode === 'backend' ? 'backend' : 'frontend';
      ioService.setAdapter(
        activeIoMode === 'backend'
          ? createMockSpringBootBoardIoAdapter()
          : { name: 'frontend-default' }
      );
    }
  });

  Object.assign(window, { univer, univerAPI, board });
}
