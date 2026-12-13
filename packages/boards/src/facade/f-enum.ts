import {
  ColumnSeparatorType,
  DocumentFlavor,
  SectionType,
} from '@univerjs/core';
import { FEnum } from '@univerjs/core/facade';
import {
  BoardBackgroundType,
  BoardConnectorLabelAnchor,
  BoardConnectorLabelOffsetSpace,
  BoardConnectorLabelOrientation,
  BoardConnectorLabelSide,
  BoardConnectorLabelSizing,
  BoardConnectorRouting,
  BoardConnectorRoutingMode,
  BoardConnectorSite,
  BoardContainerKind,
  BoardCustomShapeType,
  BoardElementOrderPlacement,
  BoardElementType,
  BoardERDCardinality,
  BoardERDRelationType,
  BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutAlignment,
  BoardFacadeLayeredLayoutDirection,
  BoardFacadeNextAvailableBoundsPlacement,
  BoardInkHandleKind,
  BoardInkPointType,
  BoardInkTool,
  BoardInteractionMode,
  BoardMindMapBranchLineType,
  BoardMindMapNodeSide,
  BoardMindMapStructureKind,
  BoardPageSizePreset,
  BoardPageType,
  BoardSequenceMessageType,
  BoardSequenceShapeType,
  BoardSwimlaneOrientation,
  BoardTableBorderDashEnum,
  BoardTableBorderPresetEnum,
  BoardTableDiagramPreset,
  BoardTableFillTypeEnum,
  BoardTableGradientFillTypeEnum,
  BoardTablePictureFillModeEnum,
  BoardTableTextDirectionEnum,
  BoardTableVerticalAlignEnum,
  BoardToolType,
  BoardTransitionDirection,
  BoardTransitionSpeed,
  BoardTransitionType,
  BoardUMLClassRelationType,
  ChartAggregationTarget,
  ChartAllSeriesStyleTarget,
  ChartAppearanceTarget,
  ChartAreaLineStyle,
  ChartAxisName,
  ChartAxisPointerTarget,
  ChartAxisTarget,
  ChartAxisTickPosition,
  ChartChordFocusMode,
  ChartChordLabelPosition,
  ChartChordRibbonColorMode,
  ChartGaugeMode,
  ChartGaugePointerShape,
  ChartInvalidValueType,
  ChartLabelAlignEnum,
  ChartLegendPositionEnum,
  ChartLinePointShape,
  ChartMarkLineLabelPosition,
  ChartPieLabelPosition,
  ChartPieSecondaryPlotType,
  ChartRadarShape,
  ChartRelationChartLayoutEnum,
  ChartSelectModeEnum,
  ChartSemanticAxis,
  ChartSeriesAxis,
  ChartSeriesClearTarget,
  ChartSeriesLabelPosition,
  ChartSeriesTypeString,
  ChartSunburstLabelPosition,
  ChartThemeName,
  ChartTitlePositionEnum,
  ChartTreemapParentLabelLayout,
  ChartTrendlineType,
  ChartTypeString,
  ChartVisualMapType,
  ChartWaterfallPointRole,
  ChartWaterfallStackTypeEnum,
  ChartWaterfallStyleTarget,
  ChartWordCloudShapeEnum,
  FormulaShapeResultStatus,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  ShapeImageSourceTypeEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeOperatorEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
} from '@yudaocode/univer-boards';

export interface IFBoardsEnumMixin {
  BoardBackgroundType: typeof BoardBackgroundType;
  BoardConnectorLabelAnchor: typeof BoardConnectorLabelAnchor;
  BoardConnectorLabelOffsetSpace: typeof BoardConnectorLabelOffsetSpace;
  BoardConnectorLabelOrientation: typeof BoardConnectorLabelOrientation;
  BoardConnectorLabelSide: typeof BoardConnectorLabelSide;
  BoardConnectorLabelSizing: typeof BoardConnectorLabelSizing;
  BoardConnectorRouting: typeof BoardConnectorRouting;
  BoardConnectorRoutingMode: typeof BoardConnectorRoutingMode;
  BoardConnectorSite: typeof BoardConnectorSite;
  BoardContainerKind: typeof BoardContainerKind;
  BoardCustomShapeType: typeof BoardCustomShapeType;
  BoardERDCardinality: typeof BoardERDCardinality;
  BoardERDRelationType: typeof BoardERDRelationType;
  BoardElementOrderPlacement: typeof BoardElementOrderPlacement;
  BoardElementType: typeof BoardElementType;
  BoardFacadeElementAlignment: typeof BoardFacadeElementAlignment;
  BoardFacadeElementDistribution: typeof BoardFacadeElementDistribution;
  BoardFacadeLayeredConnectionMode: typeof BoardFacadeLayeredConnectionMode;
  BoardFacadeLayeredLayoutAlignment: typeof BoardFacadeLayeredLayoutAlignment;
  BoardFacadeLayeredLayoutDirection: typeof BoardFacadeLayeredLayoutDirection;
  BoardFacadeNextAvailableBoundsPlacement: typeof BoardFacadeNextAvailableBoundsPlacement;
  BoardInkHandleKind: typeof BoardInkHandleKind;
  BoardInkPointType: typeof BoardInkPointType;
  BoardInkTool: typeof BoardInkTool;
  BoardInteractionMode: typeof BoardInteractionMode;
  BoardMindMapBranchLineType: typeof BoardMindMapBranchLineType;
  BoardMindMapNodeSide: typeof BoardMindMapNodeSide;
  BoardMindMapStructureKind: typeof BoardMindMapStructureKind;
  BoardPageSizePreset: typeof BoardPageSizePreset;
  BoardPageType: typeof BoardPageType;
  BoardSequenceMessageType: typeof BoardSequenceMessageType;
  BoardSequenceShapeType: typeof BoardSequenceShapeType;
  BoardSwimlaneOrientation: typeof BoardSwimlaneOrientation;
  BoardTableBorderDashEnum: typeof BoardTableBorderDashEnum;
  BoardTableBorderPresetEnum: typeof BoardTableBorderPresetEnum;
  BoardTableDiagramPreset: typeof BoardTableDiagramPreset;
  BoardTableFillTypeEnum: typeof BoardTableFillTypeEnum;
  BoardTableGradientFillTypeEnum: typeof BoardTableGradientFillTypeEnum;
  BoardTablePictureFillModeEnum: typeof BoardTablePictureFillModeEnum;
  BoardTableTextDirectionEnum: typeof BoardTableTextDirectionEnum;
  BoardTableVerticalAlignEnum: typeof BoardTableVerticalAlignEnum;
  BoardToolType: typeof BoardToolType;
  BoardTransitionDirection: typeof BoardTransitionDirection;
  BoardTransitionSpeed: typeof BoardTransitionSpeed;
  BoardTransitionType: typeof BoardTransitionType;
  BoardUMLClassRelationType: typeof BoardUMLClassRelationType;
  ChartAggregationTarget: typeof ChartAggregationTarget;
  ChartAllSeriesStyleTarget: typeof ChartAllSeriesStyleTarget;
  ChartAppearanceTarget: typeof ChartAppearanceTarget;
  ChartAreaLineStyle: typeof ChartAreaLineStyle;
  ChartAxisName: typeof ChartAxisName;
  ChartAxisPointerTarget: typeof ChartAxisPointerTarget;
  ChartAxisTarget: typeof ChartAxisTarget;
  ChartAxisTickPosition: typeof ChartAxisTickPosition;
  ChartChordFocusMode: typeof ChartChordFocusMode;
  ChartChordLabelPosition: typeof ChartChordLabelPosition;
  ChartChordRibbonColorMode: typeof ChartChordRibbonColorMode;
  ChartGaugeMode: typeof ChartGaugeMode;
  ChartGaugePointerShape: typeof ChartGaugePointerShape;
  ChartInvalidValueType: typeof ChartInvalidValueType;
  ChartLabelAlignEnum: typeof ChartLabelAlignEnum;
  ChartLegendPositionEnum: typeof ChartLegendPositionEnum;
  ChartLinePointShape: typeof ChartLinePointShape;
  ChartMarkLineLabelPosition: typeof ChartMarkLineLabelPosition;
  ChartPieLabelPosition: typeof ChartPieLabelPosition;
  ChartPieSecondaryPlotType: typeof ChartPieSecondaryPlotType;
  ChartRadarShape: typeof ChartRadarShape;
  ChartRelationChartLayoutEnum: typeof ChartRelationChartLayoutEnum;
  ChartSelectModeEnum: typeof ChartSelectModeEnum;
  ChartSemanticAxis: typeof ChartSemanticAxis;
  ChartSeriesAxis: typeof ChartSeriesAxis;
  ChartSeriesClearTarget: typeof ChartSeriesClearTarget;
  ChartSeriesLabelPosition: typeof ChartSeriesLabelPosition;
  ChartSeriesTypeString: typeof ChartSeriesTypeString;
  ChartSunburstLabelPosition: typeof ChartSunburstLabelPosition;
  ChartThemeName: typeof ChartThemeName;
  ChartTitlePositionEnum: typeof ChartTitlePositionEnum;
  ChartTreemapParentLabelLayout: typeof ChartTreemapParentLabelLayout;
  ChartTrendlineType: typeof ChartTrendlineType;
  ChartTypeString: typeof ChartTypeString;
  ChartVisualMapType: typeof ChartVisualMapType;
  ChartWaterfallPointRole: typeof ChartWaterfallPointRole;
  ChartWaterfallStackTypeEnum: typeof ChartWaterfallStackTypeEnum;
  ChartWaterfallStyleTarget: typeof ChartWaterfallStyleTarget;
  ChartWordCloudShapeEnum: typeof ChartWordCloudShapeEnum;
  ColumnSeparatorType: typeof ColumnSeparatorType;
  DocumentFlavor: typeof DocumentFlavor;
  FormulaShapeResultStatus: typeof FormulaShapeResultStatus;
  SectionType: typeof SectionType;
  ShapeArrowSizeEnum: typeof ShapeArrowSizeEnum;
  ShapeArrowTypeEnum: typeof ShapeArrowTypeEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeGradientTypeEnum: typeof ShapeGradientTypeEnum;
  ShapeImageFillModeEnum: typeof ShapeImageFillModeEnum;
  ShapeImageSourceTypeEnum: typeof ShapeImageSourceTypeEnum;
  ShapeLineCapEnum: typeof ShapeLineCapEnum;
  ShapeLineDashEnum: typeof ShapeLineDashEnum;
  ShapeLineJoinEnum: typeof ShapeLineJoinEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ShapeOperatorEnum: typeof ShapeOperatorEnum;
  ShapeTextAutoFitType: typeof ShapeTextAutoFitType;
  ShapeTextDirection: typeof ShapeTextDirection;
  ShapeTextWrapType: typeof ShapeTextWrapType;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  SmartArtCategoryEnum: typeof SmartArtCategoryEnum;
  SmartArtDirectionEnum: typeof SmartArtDirectionEnum;
  SmartArtInsertPositionEnum: typeof SmartArtInsertPositionEnum;
  SmartArtNodeRoleEnum: typeof SmartArtNodeRoleEnum;
  SmartArtTextFontSizeModeEnum: typeof SmartArtTextFontSizeModeEnum;
}

const BOARDS_ENUM_VALUES: IFBoardsEnumMixin = {
  BoardBackgroundType,
  BoardConnectorLabelAnchor,
  BoardConnectorLabelOffsetSpace,
  BoardConnectorLabelOrientation,
  BoardConnectorLabelSide,
  BoardConnectorLabelSizing,
  BoardConnectorRouting,
  BoardConnectorRoutingMode,
  BoardConnectorSite,
  BoardContainerKind,
  BoardCustomShapeType,
  BoardERDCardinality,
  BoardERDRelationType,
  BoardElementOrderPlacement,
  BoardElementType,
  BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutAlignment,
  BoardFacadeLayeredLayoutDirection,
  BoardFacadeNextAvailableBoundsPlacement,
  BoardInkHandleKind,
  BoardInkPointType,
  BoardInkTool,
  BoardInteractionMode,
  BoardMindMapBranchLineType,
  BoardMindMapNodeSide,
  BoardMindMapStructureKind,
  BoardPageSizePreset,
  BoardPageType,
  BoardSequenceMessageType,
  BoardSequenceShapeType,
  BoardSwimlaneOrientation,
  BoardTableBorderDashEnum,
  BoardTableBorderPresetEnum,
  BoardTableDiagramPreset,
  BoardTableFillTypeEnum,
  BoardTableGradientFillTypeEnum,
  BoardTablePictureFillModeEnum,
  BoardTableTextDirectionEnum,
  BoardTableVerticalAlignEnum,
  BoardToolType,
  BoardTransitionDirection,
  BoardTransitionSpeed,
  BoardTransitionType,
  BoardUMLClassRelationType,
  ChartAggregationTarget,
  ChartAllSeriesStyleTarget,
  ChartAppearanceTarget,
  ChartAreaLineStyle,
  ChartAxisName,
  ChartAxisPointerTarget,
  ChartAxisTarget,
  ChartAxisTickPosition,
  ChartChordFocusMode,
  ChartChordLabelPosition,
  ChartChordRibbonColorMode,
  ChartGaugeMode,
  ChartGaugePointerShape,
  ChartInvalidValueType,
  ChartLabelAlignEnum,
  ChartLegendPositionEnum,
  ChartLinePointShape,
  ChartMarkLineLabelPosition,
  ChartPieLabelPosition,
  ChartPieSecondaryPlotType,
  ChartRadarShape,
  ChartRelationChartLayoutEnum,
  ChartSelectModeEnum,
  ChartSemanticAxis,
  ChartSeriesAxis,
  ChartSeriesClearTarget,
  ChartSeriesLabelPosition,
  ChartSeriesTypeString,
  ChartSunburstLabelPosition,
  ChartThemeName,
  ChartTitlePositionEnum,
  ChartTreemapParentLabelLayout,
  ChartTrendlineType,
  ChartTypeString,
  ChartVisualMapType,
  ChartWaterfallPointRole,
  ChartWaterfallStackTypeEnum,
  ChartWaterfallStyleTarget,
  ChartWordCloudShapeEnum,
  ColumnSeparatorType,
  DocumentFlavor,
  FormulaShapeResultStatus,
  SectionType,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  ShapeImageSourceTypeEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeOperatorEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
};

export class FBoardsEnumMixin implements IFBoardsEnumMixin {
  get BoardBackgroundType() { return BoardBackgroundType; }
  get BoardConnectorLabelAnchor() { return BoardConnectorLabelAnchor; }
  get BoardConnectorLabelOffsetSpace() { return BoardConnectorLabelOffsetSpace; }
  get BoardConnectorLabelOrientation() { return BoardConnectorLabelOrientation; }
  get BoardConnectorLabelSide() { return BoardConnectorLabelSide; }
  get BoardConnectorLabelSizing() { return BoardConnectorLabelSizing; }
  get BoardConnectorRouting() { return BoardConnectorRouting; }
  get BoardConnectorRoutingMode() { return BoardConnectorRoutingMode; }
  get BoardConnectorSite() { return BoardConnectorSite; }
  get BoardContainerKind() { return BoardContainerKind; }
  get BoardCustomShapeType() { return BoardCustomShapeType; }
  get BoardERDCardinality() { return BoardERDCardinality; }
  get BoardERDRelationType() { return BoardERDRelationType; }
  get BoardElementOrderPlacement() { return BoardElementOrderPlacement; }
  get BoardElementType() { return BoardElementType; }
  get BoardFacadeElementAlignment() { return BoardFacadeElementAlignment; }
  get BoardFacadeElementDistribution() { return BoardFacadeElementDistribution; }
  get BoardFacadeLayeredConnectionMode() { return BoardFacadeLayeredConnectionMode; }
  get BoardFacadeLayeredLayoutAlignment() { return BoardFacadeLayeredLayoutAlignment; }
  get BoardFacadeLayeredLayoutDirection() { return BoardFacadeLayeredLayoutDirection; }
  get BoardFacadeNextAvailableBoundsPlacement() { return BoardFacadeNextAvailableBoundsPlacement; }
  get BoardInkHandleKind() { return BoardInkHandleKind; }
  get BoardInkPointType() { return BoardInkPointType; }
  get BoardInkTool() { return BoardInkTool; }
  get BoardInteractionMode() { return BoardInteractionMode; }
  get BoardMindMapBranchLineType() { return BoardMindMapBranchLineType; }
  get BoardMindMapNodeSide() { return BoardMindMapNodeSide; }
  get BoardMindMapStructureKind() { return BoardMindMapStructureKind; }
  get BoardPageSizePreset() { return BoardPageSizePreset; }
  get BoardPageType() { return BoardPageType; }
  get BoardSequenceMessageType() { return BoardSequenceMessageType; }
  get BoardSequenceShapeType() { return BoardSequenceShapeType; }
  get BoardSwimlaneOrientation() { return BoardSwimlaneOrientation; }
  get BoardTableBorderDashEnum() { return BoardTableBorderDashEnum; }
  get BoardTableBorderPresetEnum() { return BoardTableBorderPresetEnum; }
  get BoardTableDiagramPreset() { return BoardTableDiagramPreset; }
  get BoardTableFillTypeEnum() { return BoardTableFillTypeEnum; }
  get BoardTableGradientFillTypeEnum() { return BoardTableGradientFillTypeEnum; }
  get BoardTablePictureFillModeEnum() { return BoardTablePictureFillModeEnum; }
  get BoardTableTextDirectionEnum() { return BoardTableTextDirectionEnum; }
  get BoardTableVerticalAlignEnum() { return BoardTableVerticalAlignEnum; }
  get BoardToolType() { return BoardToolType; }
  get BoardTransitionDirection() { return BoardTransitionDirection; }
  get BoardTransitionSpeed() { return BoardTransitionSpeed; }
  get BoardTransitionType() { return BoardTransitionType; }
  get BoardUMLClassRelationType() { return BoardUMLClassRelationType; }
  get ChartAggregationTarget() { return ChartAggregationTarget; }
  get ChartAllSeriesStyleTarget() { return ChartAllSeriesStyleTarget; }
  get ChartAppearanceTarget() { return ChartAppearanceTarget; }
  get ChartAreaLineStyle() { return ChartAreaLineStyle; }
  get ChartAxisName() { return ChartAxisName; }
  get ChartAxisPointerTarget() { return ChartAxisPointerTarget; }
  get ChartAxisTarget() { return ChartAxisTarget; }
  get ChartAxisTickPosition() { return ChartAxisTickPosition; }
  get ChartChordFocusMode() { return ChartChordFocusMode; }
  get ChartChordLabelPosition() { return ChartChordLabelPosition; }
  get ChartChordRibbonColorMode() { return ChartChordRibbonColorMode; }
  get ChartGaugeMode() { return ChartGaugeMode; }
  get ChartGaugePointerShape() { return ChartGaugePointerShape; }
  get ChartInvalidValueType() { return ChartInvalidValueType; }
  get ChartLabelAlignEnum() { return ChartLabelAlignEnum; }
  get ChartLegendPositionEnum() { return ChartLegendPositionEnum; }
  get ChartLinePointShape() { return ChartLinePointShape; }
  get ChartMarkLineLabelPosition() { return ChartMarkLineLabelPosition; }
  get ChartPieLabelPosition() { return ChartPieLabelPosition; }
  get ChartPieSecondaryPlotType() { return ChartPieSecondaryPlotType; }
  get ChartRadarShape() { return ChartRadarShape; }
  get ChartRelationChartLayoutEnum() { return ChartRelationChartLayoutEnum; }
  get ChartSelectModeEnum() { return ChartSelectModeEnum; }
  get ChartSemanticAxis() { return ChartSemanticAxis; }
  get ChartSeriesAxis() { return ChartSeriesAxis; }
  get ChartSeriesClearTarget() { return ChartSeriesClearTarget; }
  get ChartSeriesLabelPosition() { return ChartSeriesLabelPosition; }
  get ChartSeriesTypeString() { return ChartSeriesTypeString; }
  get ChartSunburstLabelPosition() { return ChartSunburstLabelPosition; }
  get ChartThemeName() { return ChartThemeName; }
  get ChartTitlePositionEnum() { return ChartTitlePositionEnum; }
  get ChartTreemapParentLabelLayout() { return ChartTreemapParentLabelLayout; }
  get ChartTrendlineType() { return ChartTrendlineType; }
  get ChartTypeString() { return ChartTypeString; }
  get ChartVisualMapType() { return ChartVisualMapType; }
  get ChartWaterfallPointRole() { return ChartWaterfallPointRole; }
  get ChartWaterfallStackTypeEnum() { return ChartWaterfallStackTypeEnum; }
  get ChartWaterfallStyleTarget() { return ChartWaterfallStyleTarget; }
  get ChartWordCloudShapeEnum() { return ChartWordCloudShapeEnum; }
  get ColumnSeparatorType() { return ColumnSeparatorType; }
  get DocumentFlavor() { return DocumentFlavor; }
  get FormulaShapeResultStatus() { return FormulaShapeResultStatus; }
  get SectionType() { return SectionType; }
  get ShapeArrowSizeEnum() { return ShapeArrowSizeEnum; }
  get ShapeArrowTypeEnum() { return ShapeArrowTypeEnum; }
  get ShapeFillEnum() { return ShapeFillEnum; }
  get ShapeGradientTypeEnum() { return ShapeGradientTypeEnum; }
  get ShapeImageFillModeEnum() { return ShapeImageFillModeEnum; }
  get ShapeImageSourceTypeEnum() { return ShapeImageSourceTypeEnum; }
  get ShapeLineCapEnum() { return ShapeLineCapEnum; }
  get ShapeLineDashEnum() { return ShapeLineDashEnum; }
  get ShapeLineJoinEnum() { return ShapeLineJoinEnum; }
  get ShapeLineTypeEnum() { return ShapeLineTypeEnum; }
  get ShapeOperatorEnum() { return ShapeOperatorEnum; }
  get ShapeTextAutoFitType() { return ShapeTextAutoFitType; }
  get ShapeTextDirection() { return ShapeTextDirection; }
  get ShapeTextWrapType() { return ShapeTextWrapType; }
  get ShapeTypeEnum() { return ShapeTypeEnum; }
  get SmartArtCategoryEnum() { return SmartArtCategoryEnum; }
  get SmartArtDirectionEnum() { return SmartArtDirectionEnum; }
  get SmartArtInsertPositionEnum() { return SmartArtInsertPositionEnum; }
  get SmartArtNodeRoleEnum() { return SmartArtNodeRoleEnum; }
  get SmartArtTextFontSizeModeEnum() { return SmartArtTextFontSizeModeEnum; }
}

FEnum.extend(FBoardsEnumMixin);

const cachedEnumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (cachedEnumSingleton) {
  Object.assign(cachedEnumSingleton, BOARDS_ENUM_VALUES);
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFBoardsEnumMixin {}
}
