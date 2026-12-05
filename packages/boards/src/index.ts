// Core Plugin
export {
  type IUniverBoardsConfig,
  UNIVER_BOARDS_PLUGIN_NAME,
  UniverBoardsPlugin,
} from './plugin';

// Unit Model & Presets
export { BoardUnitModel, type IBoardUnitPropsPatch } from './models/board-unit-model';
export {
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
} from './presets/board-presets';

// Schema & Element Types
export {
  BOARD_STICKY_PALETTE,
  type BoardChartType,
  type BoardConnectorMarker,
  type BoardElementType,
  type BoardEntityCardKind,
  type BoardGridStyle,
  type BoardMindmapDirection,
  type BoardPortSide,
  type BoardRouteType,
  type BoardShapeType,
  type BoardStickyColor,
  createDefaultBoardElement,
  type IBoardChartElement,
  type IBoardChartSeries,
  type IBoardCommentPin,
  type IBoardCommentReply,
  type IBoardConnectorElement,
  type IBoardConnectorEndpoint,
  type IBoardElement,
  type IBoardElementBase,
  type IBoardEntityCardElement,
  type IBoardEntityField,
  type IBoardFrameElement,
  type IBoardImageElement,
  type IBoardInkElement,
  type IBoardInkPoint,
  type IBoardMindmapElement,
  type IBoardShapeElement,
  type IBoardStickyColorSpec,
  type IBoardStickyElement,
  type IBoardSwimlaneElement,
  type IBoardSwimlaneItem,
  type IBoardTableElement,
  type IBoardTextElement,
  type IBoardUnitData,
  type IBoardViewport,
  MINDMAP_BRANCH_PALETTE,
  resolveStickyPalette,
} from './types/board-data';

// Pure-TS Routing & Mindmap Layout Engines
export {
  computeBoardConnectorPath,
  getElementPortPoint,
  type IBoardConnectorComputedPath,
  type IBoardPoint,
  type IBoardRect,
  resolveAutoPortPair,
} from './engine/connector-router';
export {
  getMindmapDescendantIds,
  type IMindmapLayoutOptions,
  isMindmapNodeCollapsedHidden,
  layoutBoardMindmap,
} from './engine/mindmap-layout';

// Bidirectional Mermaid Engine
export {
  detectMermaidDiagramType,
  exportBoardToMermaid,
  type FlowchartDirection,
  type IExportBoardMermaidOptions,
  type IMermaidPresetTemplate,
  type IParseMermaidOptions,
  MERMAID_PRESET_TEMPLATES,
  type MermaidDiagramKind,
  parseMermaidToBoardElements,
} from './mermaid/mermaid-codec';

// Multi-Format Exporters
export {
  buildShapeSvgPath,
  computeBoardBounds,
  escapeXml,
  exportBoardToCsv,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  type IBoardBounds,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardSvgOptions,
  type IImportCsvStickiesOptions,
  importCsvToBoardStickies,
  parseRfc4180Csv,
} from './exporter';

// Services
export {
  type BoardExportFormat,
  BoardIoService,
  type IBoardExportEvent,
  type IBoardIoAdapter,
  IBoardIoService,
} from './services/board-io.service';
export {
  type BoardActiveTool,
  BoardSelectionService,
  type IBoardPresentationState,
  IBoardSelectionService,
  type IBoardWorkshopTimerState,
} from './services/board-selection.service';

// Commands & Mutations
export {
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  type BoardAlignmentMode,
  DeleteBoardElementsCommand,
  GroupBoardElementsInFrameCommand,
  type IAddBoardCommentCommandParams,
  type IAddBoardElementsCommandParams,
  type IAddMindmapChildCommandParams,
  type IAddMindmapSiblingCommandParams,
  type IAlignBoardElementsCommandParams,
  type IDeleteBoardElementsCommandParams,
  type IGroupBoardElementsInFrameCommandParams,
  type IImportMermaidToBoardCommandParams,
  type ILayoutBoardMindmapCommandParams,
  ImportMermaidToBoardCommand,
  type IReplaceBoardSnapshotCommandParams,
  type ISetBoardViewportCommandParams,
  type IUpdateBoardElementsCommandParams,
  type IUpdateBoardPropsCommandParams,
  type IVoteBoardStickyCommandParams,
  LayoutBoardMindmapCommand,
  ReplaceBoardSnapshotCommand,
  SetBoardViewportCommand,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
  VoteBoardStickyCommand,
} from './commands/commands/board.command';
export {
  ApplyBoardSnapshotMutation,
  type IApplyBoardSnapshotMutationParams,
  type ISetBoardViewportMutationParams,
  SetBoardViewportMutation,
} from './commands/mutations/board.mutation';

export const VERSION = '1.6.217';
