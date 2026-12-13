import { HorizontalAlign, ImageSourceType } from '@univerjs/core';
import { FEnum } from '@univerjs/core/facade';
import {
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
  ImageFillModeEnum,
  PdfAnnotationType,
  PdfElementType,
  PdfImageSourceType,
  PdfListKind,
  PdfListPresetId,
  PdfObjectType,
  PdfTableBorderStyle,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeBevelPresetEnum,
  ShapeCameraPresetEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  ShapeImageSourceTypeEnum,
  ShapeLightRigDirectionEnum,
  ShapeLightRigPresetEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeMaterialPresetEnum,
  ShapeOperatorEnum,
  ShapeSketchTypeEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextVerticalAlign,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
} from '@yudaocode/univer-pdfs';

const PDF_FACADE_ENUM_ENTRIES = {
  PdfObjectType,
  PdfElementType,
  PdfAnnotationType,
  PdfListKind,
  PdfListPresetId,
  PdfTextAnchor,
  PdfTableCellVerticalAlign,
  PdfTableBorderStyle,
  PdfImageSourceType,
  FormulaShapeResultStatus,
  // 39 Chart* Enums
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
  // Shape* & ImageFillModeEnum Enums
  ImageFillModeEnum,
  ShapeImageFillModeEnum,
  ShapeImageSourceTypeEnum,
  ShapeTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeLineTypeEnum,
  ShapeLineDashEnum,
  ShapeLineCapEnum,
  ShapeLineJoinEnum,
  ShapeArrowTypeEnum,
  ShapeArrowSizeEnum,
  ShapeSketchTypeEnum,
  ShapeCameraPresetEnum,
  ShapeLightRigDirectionEnum,
  ShapeLightRigPresetEnum,
  ShapeMaterialPresetEnum,
  ShapeBevelPresetEnum,
  ShapeOperatorEnum,
  ShapeTextDirection,
  ShapeTextAutoFitType,
  ShapeTextWrapType,
  ShapeTextVerticalAlign,
  // 5 SmartArt* Enums
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
} as const;

export interface IFEnumPdfsMixin {
  HorizontalAlign: typeof HorizontalAlign;
  ImageSourceType: typeof ImageSourceType;
  PdfObjectType: typeof PdfObjectType;
  PdfElementType: typeof PdfElementType;
  PdfAnnotationType: typeof PdfAnnotationType;
  PdfListKind: typeof PdfListKind;
  PdfListPresetId: typeof PdfListPresetId;
  PdfTextAnchor: typeof PdfTextAnchor;
  PdfTableCellVerticalAlign: typeof PdfTableCellVerticalAlign;
  PdfTableBorderStyle: typeof PdfTableBorderStyle;
  PdfImageSourceType: typeof PdfImageSourceType;
  FormulaShapeResultStatus: typeof FormulaShapeResultStatus;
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
  ImageFillModeEnum: typeof ImageFillModeEnum;
  ShapeImageFillModeEnum: typeof ShapeImageFillModeEnum;
  ShapeImageSourceTypeEnum: typeof ShapeImageSourceTypeEnum;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeGradientTypeEnum: typeof ShapeGradientTypeEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ShapeLineDashEnum: typeof ShapeLineDashEnum;
  ShapeLineCapEnum: typeof ShapeLineCapEnum;
  ShapeLineJoinEnum: typeof ShapeLineJoinEnum;
  ShapeArrowTypeEnum: typeof ShapeArrowTypeEnum;
  ShapeArrowSizeEnum: typeof ShapeArrowSizeEnum;
  ShapeSketchTypeEnum: typeof ShapeSketchTypeEnum;
  ShapeCameraPresetEnum: typeof ShapeCameraPresetEnum;
  ShapeLightRigDirectionEnum: typeof ShapeLightRigDirectionEnum;
  ShapeLightRigPresetEnum: typeof ShapeLightRigPresetEnum;
  ShapeMaterialPresetEnum: typeof ShapeMaterialPresetEnum;
  ShapeBevelPresetEnum: typeof ShapeBevelPresetEnum;
  ShapeOperatorEnum: typeof ShapeOperatorEnum;
  ShapeTextDirection: typeof ShapeTextDirection;
  ShapeTextAutoFitType: typeof ShapeTextAutoFitType;
  ShapeTextWrapType: typeof ShapeTextWrapType;
  ShapeTextVerticalAlign: typeof ShapeTextVerticalAlign;
  SmartArtCategoryEnum: typeof SmartArtCategoryEnum;
  SmartArtDirectionEnum: typeof SmartArtDirectionEnum;
  SmartArtInsertPositionEnum: typeof SmartArtInsertPositionEnum;
  SmartArtNodeRoleEnum: typeof SmartArtNodeRoleEnum;
  SmartArtTextFontSizeModeEnum: typeof SmartArtTextFontSizeModeEnum;
}

export class FEnumPdfsMixin {
  get PdfObjectType(): typeof PdfObjectType {
    return PdfObjectType;
  }

  get PdfElementType(): typeof PdfElementType {
    return PdfElementType;
  }

  get PdfAnnotationType(): typeof PdfAnnotationType {
    return PdfAnnotationType;
  }

  get PdfListKind(): typeof PdfListKind {
    return PdfListKind;
  }

  get PdfListPresetId(): typeof PdfListPresetId {
    return PdfListPresetId;
  }

  get PdfTextAnchor(): typeof PdfTextAnchor {
    return PdfTextAnchor;
  }

  get PdfTableCellVerticalAlign(): typeof PdfTableCellVerticalAlign {
    return PdfTableCellVerticalAlign;
  }

  get PdfTableBorderStyle(): typeof PdfTableBorderStyle {
    return PdfTableBorderStyle;
  }

  get PdfImageSourceType(): typeof PdfImageSourceType {
    return PdfImageSourceType;
  }

  get FormulaShapeResultStatus(): typeof FormulaShapeResultStatus {
    return FormulaShapeResultStatus;
  }

  get ChartAggregationTarget(): typeof ChartAggregationTarget {
    return ChartAggregationTarget;
  }

  get ChartAllSeriesStyleTarget(): typeof ChartAllSeriesStyleTarget {
    return ChartAllSeriesStyleTarget;
  }

  get ChartAppearanceTarget(): typeof ChartAppearanceTarget {
    return ChartAppearanceTarget;
  }

  get ChartAreaLineStyle(): typeof ChartAreaLineStyle {
    return ChartAreaLineStyle;
  }

  get ChartAxisName(): typeof ChartAxisName {
    return ChartAxisName;
  }

  get ChartAxisPointerTarget(): typeof ChartAxisPointerTarget {
    return ChartAxisPointerTarget;
  }

  get ChartAxisTarget(): typeof ChartAxisTarget {
    return ChartAxisTarget;
  }

  get ChartAxisTickPosition(): typeof ChartAxisTickPosition {
    return ChartAxisTickPosition;
  }

  get ChartChordFocusMode(): typeof ChartChordFocusMode {
    return ChartChordFocusMode;
  }

  get ChartChordLabelPosition(): typeof ChartChordLabelPosition {
    return ChartChordLabelPosition;
  }

  get ChartChordRibbonColorMode(): typeof ChartChordRibbonColorMode {
    return ChartChordRibbonColorMode;
  }

  get ChartGaugeMode(): typeof ChartGaugeMode {
    return ChartGaugeMode;
  }

  get ChartGaugePointerShape(): typeof ChartGaugePointerShape {
    return ChartGaugePointerShape;
  }

  get ChartInvalidValueType(): typeof ChartInvalidValueType {
    return ChartInvalidValueType;
  }

  get ChartLabelAlignEnum(): typeof ChartLabelAlignEnum {
    return ChartLabelAlignEnum;
  }

  get ChartLegendPositionEnum(): typeof ChartLegendPositionEnum {
    return ChartLegendPositionEnum;
  }

  get ChartLinePointShape(): typeof ChartLinePointShape {
    return ChartLinePointShape;
  }

  get ChartMarkLineLabelPosition(): typeof ChartMarkLineLabelPosition {
    return ChartMarkLineLabelPosition;
  }

  get ChartPieLabelPosition(): typeof ChartPieLabelPosition {
    return ChartPieLabelPosition;
  }

  get ChartPieSecondaryPlotType(): typeof ChartPieSecondaryPlotType {
    return ChartPieSecondaryPlotType;
  }

  get ChartRadarShape(): typeof ChartRadarShape {
    return ChartRadarShape;
  }

  get ChartRelationChartLayoutEnum(): typeof ChartRelationChartLayoutEnum {
    return ChartRelationChartLayoutEnum;
  }

  get ChartSelectModeEnum(): typeof ChartSelectModeEnum {
    return ChartSelectModeEnum;
  }

  get ChartSemanticAxis(): typeof ChartSemanticAxis {
    return ChartSemanticAxis;
  }

  get ChartSeriesAxis(): typeof ChartSeriesAxis {
    return ChartSeriesAxis;
  }

  get ChartSeriesClearTarget(): typeof ChartSeriesClearTarget {
    return ChartSeriesClearTarget;
  }

  get ChartSeriesLabelPosition(): typeof ChartSeriesLabelPosition {
    return ChartSeriesLabelPosition;
  }

  get ChartSeriesTypeString(): typeof ChartSeriesTypeString {
    return ChartSeriesTypeString;
  }

  get ChartSunburstLabelPosition(): typeof ChartSunburstLabelPosition {
    return ChartSunburstLabelPosition;
  }

  get ChartThemeName(): typeof ChartThemeName {
    return ChartThemeName;
  }

  get ChartTitlePositionEnum(): typeof ChartTitlePositionEnum {
    return ChartTitlePositionEnum;
  }

  get ChartTreemapParentLabelLayout(): typeof ChartTreemapParentLabelLayout {
    return ChartTreemapParentLabelLayout;
  }

  get ChartTrendlineType(): typeof ChartTrendlineType {
    return ChartTrendlineType;
  }

  get ChartTypeString(): typeof ChartTypeString {
    return ChartTypeString;
  }

  get ChartVisualMapType(): typeof ChartVisualMapType {
    return ChartVisualMapType;
  }

  get ChartWaterfallPointRole(): typeof ChartWaterfallPointRole {
    return ChartWaterfallPointRole;
  }

  get ChartWaterfallStackTypeEnum(): typeof ChartWaterfallStackTypeEnum {
    return ChartWaterfallStackTypeEnum;
  }

  get ChartWaterfallStyleTarget(): typeof ChartWaterfallStyleTarget {
    return ChartWaterfallStyleTarget;
  }

  get ChartWordCloudShapeEnum(): typeof ChartWordCloudShapeEnum {
    return ChartWordCloudShapeEnum;
  }

  get ImageFillModeEnum(): typeof ImageFillModeEnum {
    return ImageFillModeEnum;
  }

  get ShapeImageFillModeEnum(): typeof ShapeImageFillModeEnum {
    return ShapeImageFillModeEnum;
  }

  get ShapeImageSourceTypeEnum(): typeof ShapeImageSourceTypeEnum {
    return ShapeImageSourceTypeEnum;
  }

  get ShapeTypeEnum(): typeof ShapeTypeEnum {
    return ShapeTypeEnum;
  }

  get ShapeFillEnum(): typeof ShapeFillEnum {
    return ShapeFillEnum;
  }

  get ShapeGradientTypeEnum(): typeof ShapeGradientTypeEnum {
    return ShapeGradientTypeEnum;
  }

  get ShapeLineTypeEnum(): typeof ShapeLineTypeEnum {
    return ShapeLineTypeEnum;
  }

  get ShapeLineDashEnum(): typeof ShapeLineDashEnum {
    return ShapeLineDashEnum;
  }

  get ShapeLineCapEnum(): typeof ShapeLineCapEnum {
    return ShapeLineCapEnum;
  }

  get ShapeLineJoinEnum(): typeof ShapeLineJoinEnum {
    return ShapeLineJoinEnum;
  }

  get ShapeArrowTypeEnum(): typeof ShapeArrowTypeEnum {
    return ShapeArrowTypeEnum;
  }

  get ShapeArrowSizeEnum(): typeof ShapeArrowSizeEnum {
    return ShapeArrowSizeEnum;
  }

  get ShapeSketchTypeEnum(): typeof ShapeSketchTypeEnum {
    return ShapeSketchTypeEnum;
  }

  get ShapeCameraPresetEnum(): typeof ShapeCameraPresetEnum {
    return ShapeCameraPresetEnum;
  }

  get ShapeLightRigDirectionEnum(): typeof ShapeLightRigDirectionEnum {
    return ShapeLightRigDirectionEnum;
  }

  get ShapeLightRigPresetEnum(): typeof ShapeLightRigPresetEnum {
    return ShapeLightRigPresetEnum;
  }

  get ShapeMaterialPresetEnum(): typeof ShapeMaterialPresetEnum {
    return ShapeMaterialPresetEnum;
  }

  get ShapeBevelPresetEnum(): typeof ShapeBevelPresetEnum {
    return ShapeBevelPresetEnum;
  }

  get ShapeOperatorEnum(): typeof ShapeOperatorEnum {
    return ShapeOperatorEnum;
  }

  get ShapeTextDirection(): typeof ShapeTextDirection {
    return ShapeTextDirection;
  }

  get ShapeTextAutoFitType(): typeof ShapeTextAutoFitType {
    return ShapeTextAutoFitType;
  }

  get ShapeTextWrapType(): typeof ShapeTextWrapType {
    return ShapeTextWrapType;
  }

  get ShapeTextVerticalAlign(): typeof ShapeTextVerticalAlign {
    return ShapeTextVerticalAlign;
  }

  get SmartArtCategoryEnum(): typeof SmartArtCategoryEnum {
    return SmartArtCategoryEnum;
  }

  get SmartArtDirectionEnum(): typeof SmartArtDirectionEnum {
    return SmartArtDirectionEnum;
  }

  get SmartArtInsertPositionEnum(): typeof SmartArtInsertPositionEnum {
    return SmartArtInsertPositionEnum;
  }

  get SmartArtNodeRoleEnum(): typeof SmartArtNodeRoleEnum {
    return SmartArtNodeRoleEnum;
  }

  get SmartArtTextFontSizeModeEnum(): typeof SmartArtTextFontSizeModeEnum {
    return SmartArtTextFontSizeModeEnum;
  }
}

FEnum.extend(FEnumPdfsMixin);

// Ensure already-cached `FEnum.get()` singleton also exposes all PDF & shared enums immediately
const cachedEnumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (cachedEnumSingleton) {
  for (const [key, val] of Object.entries(PDF_FACADE_ENUM_ENTRIES)) {
    cachedEnumSingleton[key] = val;
  }
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFEnumPdfsMixin {}
}
