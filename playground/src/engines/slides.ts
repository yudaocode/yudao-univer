import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import {
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  importPptxBytes,
  type ISlideIoAdapter,
  ISlideSelectionService,
  ReplaceSlideSnapshotCommand,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import { UniverSlidesUIPlugin } from '@yudaocode/univer-slides-ui';
import SlidesUIZhCN from '@yudaocode/univer-slides-ui/locale/zh-CN';

import '@yudaocode/univer-slides/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-slides-ui/lib/index.css';

function createMockSpringBootSlideIoAdapter(): ISlideIoAdapter {
  return {
    importPptx: async (source, options) => {
      const byteLength =
        source instanceof Blob ? source.size : source.byteLength;
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Slides 后端导入钩子] POST /admin-api/infra/slides/import -> ${options?.name ?? '演示文稿.pptx'} (${Math.max(1, Math.round(byteLength / 1024))} KB)`,
        },
        '*'
      );
      return importPptxBytes(source, options);
    },
    exportPptx: async (snapshot, options) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Slides 后端导出钩子] POST /admin-api/infra/slides/export?format=pptx -> unit=${snapshot.id} (${snapshot.slideOrder.length} 页)`,
        },
        '*'
      );
      return exportPptxBytes(snapshot, options);
    },
    exportPdf: async (snapshot, options) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Slides 后端导出钩子] POST /admin-api/infra/slides/export?format=pdf -> unit=${snapshot.id} (${snapshot.slideOrder.length} 页)`,
        },
        '*'
      );
      return exportSlidesToPdfBytes(snapshot, options);
    },
    onSave: async (snapshot) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Slides 后端保存钩子] PUT /admin-api/infra/slides/deck/${snapshot.id} -> "${snapshot.name}" 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapSlides(container: HTMLElement): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  const ioMode = params.get('io') === 'backend' ? 'backend' : 'frontend';

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, SlidesUIZhCN),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, {
    container,
  });
  univer.registerPlugin(UniverSlidesPlugin, {
    io: ioMode === 'backend' ? createMockSpringBootSlideIoAdapter() : undefined,
  });
  univer.registerPlugin(UniverSlidesUIPlugin, {
    defaultOpenInspector: true,
  });

  const univerAPI = FUniver.newAPI(univer);
  const initialData =
    preset === 'pure' ? createDefaultSlideUnitData() : createSampleExecutiveDeckData();
  const slideDeck = univerAPI.createSlideDeck(initialData);

  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_SLIDE_SET_PRESET') {
      const nextSnapshot =
        data.preset === 'pure'
          ? createDefaultSlideUnitData({ id: slideDeck.getId() })
          : createSampleExecutiveDeckData({ id: slideDeck.getId() });
      univerAPI.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
        unitId: slideDeck.getId(),
        snapshot: nextSnapshot,
      });
      const selService = univer.__getInjector().get(ISlideSelectionService);
      selService.setActiveSlide(slideDeck.getId(), nextSnapshot.activeSlideId);
    } else if (data.type === 'UNIVER_SLIDE_SET_IO_MODE') {
      if (data.ioMode === 'backend') {
        univerAPI.setSlideIoAdapter(createMockSpringBootSlideIoAdapter());
      } else {
        univerAPI.setSlideIoAdapter({});
      }
    }
  });

  Object.assign(window, { univer, univerAPI, slideDeck });
}
