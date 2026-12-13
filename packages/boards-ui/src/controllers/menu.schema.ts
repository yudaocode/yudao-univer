import type { IAccessor } from '@univerjs/core';
import {
  type IMenuButtonItem,
  MenuItemType,
  MenuManagerPosition,
  type MenuSchemaType,
  RibbonInsertGroup,
  RibbonStartGroup,
  RibbonViewGroup,
} from '@univerjs/ui';
import {
  AddBoardElementsCommand,
  IBoardSelectionService,
} from '@yudaocode/univer-boards';
import { map } from 'rxjs';
import {
  ExportBoardFileOperation,
  FitBoardToScreenOperation,
  InsertBoardContainerOperation,
  InsertBoardSwimlaneOperation,
  OpenBoardMermaidModalOperation,
  OpenBoardPrintModalOperation,
  OpenBoardResourceModalOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  ToggleBoardInspectorOperation,
} from '../operations/board-ui.operation';

export const BOARDS_RIBBON_TAB = 'ribbon.boards';
export const BOARDS_RIBBON_GROUP = 'ribbon.boards.workshop';

export const boardsRootMenuExtension: MenuSchemaType = {
  [MenuManagerPosition.RIBBON]: {
    [BOARDS_RIBBON_TAB]: {
      order: 2,
      title: 'boards.ribbon.boardTab',
      [BOARDS_RIBBON_GROUP]: {
        order: 0,
        title: 'boards.ribbon.boardTab',
      },
    },
  },
};

function makeSimpleMenuBtn(config: {
  id: string;
  commandId?: string;
  title: string;
  label?: string;
  icon: string;
  params?: Record<string, unknown>;
}): () => IMenuButtonItem {
  return () => ({
    id: config.id,
    commandId: config.commandId ?? config.id,
    type: MenuItemType.BUTTON,
    title: config.title,
    label: config.label,
    tooltip: config.title,
    icon: config.icon,
    params: config.params,
  });
}

export const BoardSelectToolMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IBoardSelectionService);
  return {
    id: 'boards-ui.menu.tool-select',
    commandId: SetBoardToolOperation.id,
    type: MenuItemType.BUTTON,
    title: 'boards.ribbon.selectTool',
    tooltip: 'boards.ribbon.selectTool',
    icon: 'BoardSelectIcon',
    params: { tool: 'select' },
    activated$: sel.activeTool$.pipe(map((t) => t === 'select')),
  };
};

export const BoardHandToolMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IBoardSelectionService);
  return {
    id: 'boards-ui.menu.tool-hand',
    commandId: SetBoardToolOperation.id,
    type: MenuItemType.BUTTON,
    title: 'boards.ribbon.handTool',
    tooltip: 'boards.ribbon.handTool',
    icon: 'BoardHandIcon',
    params: { tool: 'hand' },
    activated$: sel.activeTool$.pipe(map((t) => t === 'hand')),
  };
};

export const boardsMenuSchema: MenuSchemaType = {
  [RibbonStartGroup.FORMAT]: {
    ['boards-ui.menu.tool-select']: { order: 0, menuItemFactory: BoardSelectToolMenuFactory },
    ['boards-ui.menu.tool-hand']: { order: 1, menuItemFactory: BoardHandToolMenuFactory },
    ['boards-ui.menu.add-frame']: {
      order: 2,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-frame',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertFrame',
        icon: 'BoardFrameIcon',
        params: { element: { type: 'frame' } },
      }),
    },
    ['boards-ui.menu.add-container']: {
      order: 2.5,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-container',
        commandId: InsertBoardContainerOperation.id,
        title: 'boards.ribbon.insertContainer',
        icon: 'BoardContainerIcon',
      }),
    },
    ['boards-ui.menu.add-sticky']: {
      order: 3,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-sticky',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertSticky',
        icon: 'BoardStickyIcon',
        params: { element: { type: 'sticky' } },
      }),
    },
    ['boards-ui.menu.add-shape']: {
      order: 4,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-shape',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertShape',
        icon: 'BoardShapeIcon',
        params: { element: { type: 'shape' } },
      }),
    },
    ['boards-ui.menu.add-mindmap']: {
      order: 5,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-mindmap',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertMindmap',
        icon: 'BoardMindmapIcon',
        params: { element: { type: 'mindmap' } },
      }),
    },
    ['boards-ui.menu.add-entity']: {
      order: 6,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-entity',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertEntityCard',
        icon: 'BoardEntityCardIcon',
        params: { element: { type: 'entityCard' } },
      }),
    },
    ['boards-ui.menu.add-latex']: {
      order: 7,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.add-latex',
        commandId: AddBoardElementsCommand.id,
        title: 'boards.ribbon.insertLatex',
        icon: 'BoardLatexIcon',
        params: { element: { type: 'latex' } },
      }),
    },
  },
  [RibbonInsertGroup.MEDIA]: {
    ['boards-ui.menu.mermaid-studio']: {
      order: 1,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.mermaid-studio',
        commandId: OpenBoardMermaidModalOperation.id,
        title: 'boards.ribbon.mermaidStudio',
        label: 'boards.ribbon.mermaidStudio',
        icon: 'BoardMermaidIcon',
        params: { open: true },
      }),
    },
    ['boards-ui.menu.insert-swimlane']: {
      order: 2,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.insert-swimlane',
        commandId: InsertBoardSwimlaneOperation.id,
        title: 'boards.ribbon.insertSwimlane',
        icon: 'BoardSwimlaneIcon',
      }),
    },
    ['boards-ui.menu.resource-gallery']: {
      order: 3,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.resource-gallery',
        commandId: OpenBoardResourceModalOperation.id,
        title: 'boards.ribbon.resourceGallery',
        label: 'boards.ribbon.resourceGallery',
        icon: 'BoardResourceStencilIcon',
        params: { open: true },
      }),
    },
  },
  [BOARDS_RIBBON_GROUP]: {
    ['boards-ui.menu.mermaid-sync']: {
      order: 1,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.mermaid-sync',
        commandId: OpenBoardMermaidModalOperation.id,
        title: 'boards.ribbon.mermaidStudio',
        label: 'boards.ribbon.mermaidStudio',
        icon: 'BoardMermaidIcon',
        params: { open: true },
      }),
    },
    ['boards-ui.menu.tour']: {
      order: 2,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.tour',
        commandId: StartBoardPresentationOperation.id,
        title: 'boards.ribbon.presentationTour',
        label: 'boards.ribbon.presentationTour',
        icon: 'BoardPlayTourIcon',
      }),
    },
    ['boards-ui.menu.export-svg']: {
      order: 3,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.export-svg',
        commandId: ExportBoardFileOperation.id,
        title: 'boards.ribbon.exportSvg',
        icon: 'BoardDownloadIcon',
        params: { format: 'svg' },
      }),
    },
    ['boards-ui.menu.export-pdf']: {
      order: 4,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.export-pdf',
        commandId: ExportBoardFileOperation.id,
        title: 'boards.ribbon.exportPdf',
        icon: 'BoardDownloadIcon',
        params: { format: 'pdf' },
      }),
    },
    ['boards-ui.menu.export-pptx']: {
      order: 5,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.export-pptx',
        commandId: ExportBoardFileOperation.id,
        title: 'boards.ribbon.exportPptx',
        icon: 'BoardDownloadIcon',
        params: { format: 'pptx' },
      }),
    },
    ['boards-ui.menu.print-export']: {
      order: 6,
      menuItemFactory: makeSimpleMenuBtn({
        id: 'boards-ui.menu.print-export',
        commandId: OpenBoardPrintModalOperation.id,
        title: 'boards.ribbon.printExport',
        label: 'boards.ribbon.printExport',
        icon: 'BoardPrintIcon',
        params: { open: true },
      }),
    },
  },
  [RibbonViewGroup.DISPLAY]: {
    [FitBoardToScreenOperation.id]: {
      order: 1,
      menuItemFactory: makeSimpleMenuBtn({
        id: FitBoardToScreenOperation.id,
        title: 'boards.ribbon.fitScreen',
        icon: 'BoardFitScreenIcon',
      }),
    },
    [ToggleBoardInspectorOperation.id]: {
      order: 2,
      menuItemFactory: makeSimpleMenuBtn({
        id: ToggleBoardInspectorOperation.id,
        title: 'boards.ribbon.inspector',
        label: 'boards.ribbon.inspector',
        icon: 'BoardInspectorIcon',
      }),
    },
  },
};
