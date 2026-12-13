import { FEnum } from '@univerjs/core/facade';
import {
  ChartTypeBits,
  ChartTypeString,
  FormulaShapeResultStatus,
  ImageFillModeEnum,
  PageElementTypeEnum,
  PageTypeEnum,
  PlaceholderTypeEnum,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeOperatorEnum,
  ShapeSketchTypeEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SlideBackgroundTypeEnum,
  SlideMediaTypeEnum,
  SlidePageElementTypeEnum,
  SlidePageLayoutTypeEnum,
  SlidePageSizePresetEnum,
  SlidePageTypeEnum,
  SlidePlaceholderTypeEnum,
  SlidePresentationBackgroundGraphicFitEnum,
  SlidePresentationBackgroundGraphicsTargetEnum,
  SlidePrintHandoutOrder,
  SlidePrintLayoutType,
  SlideTableBorderDashEnum,
  SlideTableBorderPresetEnum,
  SlideTableFillTypeEnum,
  SlideTableGradientFillTypeEnum,
  SlideTablePictureFillModeEnum,
  SlideTableTextDirectionEnum,
  SlideTableVerticalAlignEnum,
  SlideTransitionDirectionEnum,
  SlideTransitionSpeedEnum,
  SlideTransitionTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtLayoutPresetEnum,
  SmartArtNodeRoleEnum,
  SmartArtShapeRoleEnum,
  SmartArtTextFontSizeModeEnum,
} from '@yudaocode/univer-slides';

export interface IFSlidesEnumMixin {
  PageTypeEnum: typeof PageTypeEnum;
  SlidePageTypeEnum: typeof SlidePageTypeEnum;
  PageElementTypeEnum: typeof PageElementTypeEnum;
  SlidePageElementTypeEnum: typeof SlidePageElementTypeEnum;
  PlaceholderTypeEnum: typeof PlaceholderTypeEnum;
  SlidePlaceholderTypeEnum: typeof SlidePlaceholderTypeEnum;
  SlideBackgroundTypeEnum: typeof SlideBackgroundTypeEnum;
  SlidePageLayoutTypeEnum: typeof SlidePageLayoutTypeEnum;
  SlidePageSizePresetEnum: typeof SlidePageSizePresetEnum;
  SlidePresentationBackgroundGraphicFitEnum: typeof SlidePresentationBackgroundGraphicFitEnum;
  SlidePresentationBackgroundGraphicsTargetEnum: typeof SlidePresentationBackgroundGraphicsTargetEnum;
  SlideTransitionTypeEnum: typeof SlideTransitionTypeEnum;
  SlideTransitionDirectionEnum: typeof SlideTransitionDirectionEnum;
  SlideTransitionSpeedEnum: typeof SlideTransitionSpeedEnum;
  SlideMediaTypeEnum: typeof SlideMediaTypeEnum;
  SlideTableBorderDashEnum: typeof SlideTableBorderDashEnum;
  SlideTableBorderPresetEnum: typeof SlideTableBorderPresetEnum;
  SlideTableFillTypeEnum: typeof SlideTableFillTypeEnum;
  SlideTableGradientFillTypeEnum: typeof SlideTableGradientFillTypeEnum;
  SlideTablePictureFillModeEnum: typeof SlideTablePictureFillModeEnum;
  SlideTableTextDirectionEnum: typeof SlideTableTextDirectionEnum;
  SlideTableVerticalAlignEnum: typeof SlideTableVerticalAlignEnum;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ShapeLineDashEnum: typeof ShapeLineDashEnum;
  ShapeLineCapEnum: typeof ShapeLineCapEnum;
  ShapeLineJoinEnum: typeof ShapeLineJoinEnum;
  ShapeGradientTypeEnum: typeof ShapeGradientTypeEnum;
  ShapeArrowTypeEnum: typeof ShapeArrowTypeEnum;
  ShapeArrowSizeEnum: typeof ShapeArrowSizeEnum;
  ImageFillModeEnum: typeof ImageFillModeEnum;
  ShapeImageFillModeEnum: typeof ShapeImageFillModeEnum;
  ShapeSketchTypeEnum: typeof ShapeSketchTypeEnum;
  ShapeOperatorEnum: typeof ShapeOperatorEnum;
  ShapeTextDirection: typeof ShapeTextDirection;
  ShapeTextAutoFitType: typeof ShapeTextAutoFitType;
  ShapeTextWrapType: typeof ShapeTextWrapType;
  SmartArtCategoryEnum: typeof SmartArtCategoryEnum;
  SmartArtDirectionEnum: typeof SmartArtDirectionEnum;
  SmartArtInsertPositionEnum: typeof SmartArtInsertPositionEnum;
  SmartArtNodeRoleEnum: typeof SmartArtNodeRoleEnum;
  SmartArtShapeRoleEnum: typeof SmartArtShapeRoleEnum;
  SmartArtTextFontSizeModeEnum: typeof SmartArtTextFontSizeModeEnum;
  SmartArtLayoutPresetEnum: typeof SmartArtLayoutPresetEnum;
  ChartTypeString: typeof ChartTypeString;
  ChartTypeBits: typeof ChartTypeBits;
  FormulaShapeResultStatus: typeof FormulaShapeResultStatus;
  SlidePrintLayoutType: typeof SlidePrintLayoutType;
  SlidePrintHandoutOrder: typeof SlidePrintHandoutOrder;
  ShapeImageSourceTypeEnum: typeof SLIDE_SHAPE_IMAGE_SOURCE_TYPE_ENUM;
  ChartLinePointShape: typeof SLIDE_CHART_ENUMS.ChartLinePointShape;
  ChartThemeName: typeof SLIDE_CHART_ENUMS.ChartThemeName;
}

export class FSlidesEnumMixin extends FEnum implements IFSlidesEnumMixin {
  override get PageTypeEnum(): typeof PageTypeEnum {
    return PageTypeEnum;
  }

  override get SlidePageTypeEnum(): typeof SlidePageTypeEnum {
    return SlidePageTypeEnum;
  }

  override get PageElementTypeEnum(): typeof PageElementTypeEnum {
    return PageElementTypeEnum;
  }

  override get SlidePageElementTypeEnum(): typeof SlidePageElementTypeEnum {
    return SlidePageElementTypeEnum;
  }

  override get PlaceholderTypeEnum(): typeof PlaceholderTypeEnum {
    return PlaceholderTypeEnum;
  }

  override get SlidePlaceholderTypeEnum(): typeof SlidePlaceholderTypeEnum {
    return SlidePlaceholderTypeEnum;
  }

  override get SlideBackgroundTypeEnum(): typeof SlideBackgroundTypeEnum {
    return SlideBackgroundTypeEnum;
  }

  override get SlidePageLayoutTypeEnum(): typeof SlidePageLayoutTypeEnum {
    return SlidePageLayoutTypeEnum;
  }

  override get SlidePageSizePresetEnum(): typeof SlidePageSizePresetEnum {
    return SlidePageSizePresetEnum;
  }

  override get SlidePresentationBackgroundGraphicFitEnum(): typeof SlidePresentationBackgroundGraphicFitEnum {
    return SlidePresentationBackgroundGraphicFitEnum;
  }

  override get SlidePresentationBackgroundGraphicsTargetEnum(): typeof SlidePresentationBackgroundGraphicsTargetEnum {
    return SlidePresentationBackgroundGraphicsTargetEnum;
  }

  override get SlideTransitionTypeEnum(): typeof SlideTransitionTypeEnum {
    return SlideTransitionTypeEnum;
  }

  override get SlideTransitionDirectionEnum(): typeof SlideTransitionDirectionEnum {
    return SlideTransitionDirectionEnum;
  }

  override get SlideTransitionSpeedEnum(): typeof SlideTransitionSpeedEnum {
    return SlideTransitionSpeedEnum;
  }

  override get SlideMediaTypeEnum(): typeof SlideMediaTypeEnum {
    return SlideMediaTypeEnum;
  }

  override get SlideTableBorderDashEnum(): typeof SlideTableBorderDashEnum {
    return SlideTableBorderDashEnum;
  }

  override get SlideTableBorderPresetEnum(): typeof SlideTableBorderPresetEnum {
    return SlideTableBorderPresetEnum;
  }

  override get SlideTableFillTypeEnum(): typeof SlideTableFillTypeEnum {
    return SlideTableFillTypeEnum;
  }

  override get SlideTableGradientFillTypeEnum(): typeof SlideTableGradientFillTypeEnum {
    return SlideTableGradientFillTypeEnum;
  }

  override get SlideTablePictureFillModeEnum(): typeof SlideTablePictureFillModeEnum {
    return SlideTablePictureFillModeEnum;
  }

  override get SlideTableTextDirectionEnum(): typeof SlideTableTextDirectionEnum {
    return SlideTableTextDirectionEnum;
  }

  override get SlideTableVerticalAlignEnum(): typeof SlideTableVerticalAlignEnum {
    return SlideTableVerticalAlignEnum;
  }

  override get ShapeTypeEnum(): typeof ShapeTypeEnum {
    return ShapeTypeEnum;
  }

  override get ShapeFillEnum(): typeof ShapeFillEnum {
    return ShapeFillEnum;
  }

  override get ShapeLineTypeEnum(): typeof ShapeLineTypeEnum {
    return ShapeLineTypeEnum;
  }

  override get ShapeLineDashEnum(): typeof ShapeLineDashEnum {
    return ShapeLineDashEnum;
  }

  override get ShapeLineCapEnum(): typeof ShapeLineCapEnum {
    return ShapeLineCapEnum;
  }

  override get ShapeLineJoinEnum(): typeof ShapeLineJoinEnum {
    return ShapeLineJoinEnum;
  }

  override get ShapeGradientTypeEnum(): typeof ShapeGradientTypeEnum {
    return ShapeGradientTypeEnum;
  }

  override get ShapeArrowTypeEnum(): typeof ShapeArrowTypeEnum {
    return ShapeArrowTypeEnum;
  }

  override get ShapeArrowSizeEnum(): typeof ShapeArrowSizeEnum {
    return ShapeArrowSizeEnum;
  }

  override get ImageFillModeEnum(): typeof ImageFillModeEnum {
    return ImageFillModeEnum;
  }

  override get ShapeImageFillModeEnum(): typeof ShapeImageFillModeEnum {
    return ShapeImageFillModeEnum;
  }

  override get ShapeSketchTypeEnum(): typeof ShapeSketchTypeEnum {
    return ShapeSketchTypeEnum;
  }

  override get ShapeOperatorEnum(): typeof ShapeOperatorEnum {
    return ShapeOperatorEnum;
  }

  override get ShapeTextDirection(): typeof ShapeTextDirection {
    return ShapeTextDirection;
  }

  override get ShapeTextAutoFitType(): typeof ShapeTextAutoFitType {
    return ShapeTextAutoFitType;
  }

  override get ShapeTextWrapType(): typeof ShapeTextWrapType {
    return ShapeTextWrapType;
  }

  override get SmartArtCategoryEnum(): typeof SmartArtCategoryEnum {
    return SmartArtCategoryEnum;
  }

  override get SmartArtDirectionEnum(): typeof SmartArtDirectionEnum {
    return SmartArtDirectionEnum;
  }

  override get SmartArtInsertPositionEnum(): typeof SmartArtInsertPositionEnum {
    return SmartArtInsertPositionEnum;
  }

  override get SmartArtNodeRoleEnum(): typeof SmartArtNodeRoleEnum {
    return SmartArtNodeRoleEnum;
  }

  override get SmartArtShapeRoleEnum(): typeof SmartArtShapeRoleEnum {
    return SmartArtShapeRoleEnum;
  }

  override get SmartArtTextFontSizeModeEnum(): typeof SmartArtTextFontSizeModeEnum {
    return SmartArtTextFontSizeModeEnum;
  }

  override get SmartArtLayoutPresetEnum(): typeof SmartArtLayoutPresetEnum {
    return SmartArtLayoutPresetEnum;
  }

  override get ChartTypeString(): typeof ChartTypeString {
    return ChartTypeString;
  }

  override get ChartTypeBits(): typeof ChartTypeBits {
    return ChartTypeBits;
  }

  override get FormulaShapeResultStatus(): typeof FormulaShapeResultStatus {
    return FormulaShapeResultStatus;
  }

  override get SlidePrintLayoutType(): typeof SlidePrintLayoutType {
    return SlidePrintLayoutType;
  }

  override get SlidePrintHandoutOrder(): typeof SlidePrintHandoutOrder {
    return SlidePrintHandoutOrder;
  }

  get ShapeImageSourceTypeEnum() {
    return SLIDE_SHAPE_IMAGE_SOURCE_TYPE_ENUM;
  }

  get ChartAggregationTarget() {
    return SLIDE_CHART_ENUMS.ChartAggregationTarget;
  }
  get ChartAllSeriesStyleTarget() {
    return SLIDE_CHART_ENUMS.ChartAllSeriesStyleTarget;
  }
  get ChartAppearanceTarget() {
    return SLIDE_CHART_ENUMS.ChartAppearanceTarget;
  }
  get ChartAreaLineStyle() {
    return SLIDE_CHART_ENUMS.ChartAreaLineStyle;
  }
  get ChartAxisName() {
    return SLIDE_CHART_ENUMS.ChartAxisName;
  }
  get ChartAxisPointerTarget() {
    return SLIDE_CHART_ENUMS.ChartAxisPointerTarget;
  }
  get ChartAxisTarget() {
    return SLIDE_CHART_ENUMS.ChartAxisTarget;
  }
  get ChartAxisTickPosition() {
    return SLIDE_CHART_ENUMS.ChartAxisTickPosition;
  }
  get ChartChordFocusMode() {
    return SLIDE_CHART_ENUMS.ChartChordFocusMode;
  }
  get ChartChordLabelPosition() {
    return SLIDE_CHART_ENUMS.ChartChordLabelPosition;
  }
  get ChartChordRibbonColorMode() {
    return SLIDE_CHART_ENUMS.ChartChordRibbonColorMode;
  }
  get ChartGaugeMode() {
    return SLIDE_CHART_ENUMS.ChartGaugeMode;
  }
  get ChartGaugePointerShape() {
    return SLIDE_CHART_ENUMS.ChartGaugePointerShape;
  }
  get ChartInvalidValueType() {
    return SLIDE_CHART_ENUMS.ChartInvalidValueType;
  }
  get ChartLabelAlignEnum() {
    return SLIDE_CHART_ENUMS.ChartLabelAlignEnum;
  }
  get ChartLegendPositionEnum() {
    return SLIDE_CHART_ENUMS.ChartLegendPositionEnum;
  }
  get ChartLinePointShape() {
    return SLIDE_CHART_ENUMS.ChartLinePointShape;
  }
  get ChartMarkLineLabelPosition() {
    return SLIDE_CHART_ENUMS.ChartMarkLineLabelPosition;
  }
  get ChartPieLabelPosition() {
    return SLIDE_CHART_ENUMS.ChartPieLabelPosition;
  }
  get ChartPieSecondaryPlotType() {
    return SLIDE_CHART_ENUMS.ChartPieSecondaryPlotType;
  }
  get ChartRadarShape() {
    return SLIDE_CHART_ENUMS.ChartRadarShape;
  }
  get ChartRelationChartLayoutEnum() {
    return SLIDE_CHART_ENUMS.ChartRelationChartLayoutEnum;
  }
  get ChartSelectModeEnum() {
    return SLIDE_CHART_ENUMS.ChartSelectModeEnum;
  }
  get ChartSemanticAxis() {
    return SLIDE_CHART_ENUMS.ChartSemanticAxis;
  }
  get ChartSeriesAxis() {
    return SLIDE_CHART_ENUMS.ChartSeriesAxis;
  }
  get ChartSeriesClearTarget() {
    return SLIDE_CHART_ENUMS.ChartSeriesClearTarget;
  }
  get ChartSeriesLabelPosition() {
    return SLIDE_CHART_ENUMS.ChartSeriesLabelPosition;
  }
  get ChartSeriesTypeString() {
    return SLIDE_CHART_ENUMS.ChartSeriesTypeString;
  }
  get ChartSunburstLabelPosition() {
    return SLIDE_CHART_ENUMS.ChartSunburstLabelPosition;
  }
  get ChartThemeName() {
    return SLIDE_CHART_ENUMS.ChartThemeName;
  }
  get ChartTitlePositionEnum() {
    return SLIDE_CHART_ENUMS.ChartTitlePositionEnum;
  }
  get ChartTreemapParentLabelLayout() {
    return SLIDE_CHART_ENUMS.ChartTreemapParentLabelLayout;
  }
  get ChartTrendlineType() {
    return SLIDE_CHART_ENUMS.ChartTrendlineType;
  }
  get ChartVisualMapType() {
    return SLIDE_CHART_ENUMS.ChartVisualMapType;
  }
  get ChartWaterfallPointRole() {
    return SLIDE_CHART_ENUMS.ChartWaterfallPointRole;
  }
  get ChartWaterfallStackTypeEnum() {
    return SLIDE_CHART_ENUMS.ChartWaterfallStackTypeEnum;
  }
  get ChartWaterfallStyleTarget() {
    return SLIDE_CHART_ENUMS.ChartWaterfallStyleTarget;
  }
  get ChartWordCloudShapeEnum() {
    return SLIDE_CHART_ENUMS.ChartWordCloudShapeEnum;
  }
}

const SLIDE_SHAPE_IMAGE_SOURCE_TYPE_ENUM = {
  URL: 'URL',
  UUID: 'UUID',
  BASE64: 'BASE64',
} as const;

const SLIDE_CHART_ENUMS = {
  ChartAggregationTarget: { Aggregate: 'aggregate', TopN: 'topN' },
  ChartAllSeriesStyleTarget: {
    Border: 'border',
    Color: 'color',
    FillOpacity: 'fillOpacity',
    Label: 'label',
    Point: 'point',
    RightAxis: 'rightAxis',
  },
  ChartAppearanceTarget: { Background: 'background', Border: 'border', Font: 'font' },
  ChartAreaLineStyle: { Line: 'line', Smooth: 'smooth', Step: 'step' },
  ChartAxisName: { X: 'x', Y: 'y', RightY: 'rightY' },
  ChartAxisPointerTarget: {
    IndicatorLabelColor: 'indicatorLabelColor',
    IndicatorLabelTextColor: 'indicatorLabelTextColor',
    IndicatorLineColor: 'indicatorLineColor',
    IndicatorLineType: 'indicatorLineType',
  },
  ChartAxisTarget: {
    Min: 'min',
    Max: 'max',
    Reverse: 'reverse',
    Line: 'line',
    Tick: 'tick',
    Format: 'format',
    Label: 'label',
    GridLine: 'gridLine',
  },
  ChartAxisTickPosition: { Inside: 'inside', Outside: 'outside' },
  ChartChordFocusMode: { Adjacency: 'adjacency', Self: 'self', None: 'none' },
  ChartChordLabelPosition: { Inside: 'inside', Outside: 'outside' },
  ChartChordRibbonColorMode: { Source: 'source', Target: 'target', Gradient: 'gradient' },
  ChartGaugeMode: { Modern: 'modern', Classic: 'classic' },
  ChartGaugePointerShape: { Needle: 'needle', Slim: 'slim', Arrow: 'arrow' },
  ChartInvalidValueType: { Zero: 'zero', Break: 'break', Link: 'link' },
  ChartLabelAlignEnum: { Left: 'left', Right: 'right', Center: 'center' },
  ChartLegendPositionEnum: { Top: 'top', Left: 'left', Right: 'right', Bottom: 'bottom', Hide: 'none' },
  ChartLinePointShape: {
    Dot: 'dot',
    Dash: 'dash',
    Circle: 'circle',
    Square: 'square',
    Triangle: 'triangle',
    Diamond: 'diamond',
    Rect: 'rect',
    RoundRect: 'roundRect',
    Pin: 'pin',
    Arrow: 'arrow',
    None: 'none',
    EmptyArrow: 'emptyArrow',
    EmptyCircle: 'emptyCircle',
    EmptyDiamond: 'emptyDiamond',
    EmptyPin: 'emptyPin',
    EmptyRect: 'emptyRect',
    EmptyRoundRect: 'emptyRoundRect',
    EmptySquare: 'emptySquare',
    EmptyTriangle: 'emptyTriangle',
  },
  ChartMarkLineLabelPosition: { Start: 'start', Middle: 'middle', End: 'end' },
  ChartPieLabelPosition: { Auto: 'auto', Inside: 'inside', Outside: 'outside' },
  ChartPieSecondaryPlotType: { Pie: 'pie', Bar: 'bar' },
  ChartRadarShape: { Polygon: 'polygon', Circle: 'circle' },
  ChartRelationChartLayoutEnum: { None: 'none', Circular: 'circular', Force: 'force' },
  ChartSelectModeEnum: { Single: 'single', Multiple: 'multiple', Close: 'close' },
  ChartSemanticAxis: {
    Category: 'category',
    SecondaryCategory: 'secondaryCategory',
    PrimaryValue: 'primaryValue',
    SecondaryValue: 'secondaryValue',
  },
  ChartSeriesAxis: { Left: 'left', Right: 'right' },
  ChartSeriesClearTarget: {
    Border: 'border',
    Color: 'color',
    DataPoints: 'dataPoints',
    FillOpacity: 'fillOpacity',
    Label: 'label',
    Point: 'point',
    RightAxis: 'rightAxis',
  },
  ChartSeriesLabelPosition: {
    Auto: 'auto',
    Top: 'top',
    Bottom: 'bottom',
    Left: 'left',
    Right: 'right',
    Inside: 'inside',
    InsideBase: 'insideBase',
    InsideEnd: 'insideEnd',
    Outside: 'outside',
  },
  ChartSeriesTypeString: {
    Column: 'column',
    ColumnStacked: 'columnStacked',
    Line: 'line',
    Area: 'area',
    AreaStacked: 'areaStacked',
  },
  ChartSunburstLabelPosition: { Inside: 'inside', Outside: 'outside' },
  ChartThemeName: {
    Default: 'default',
    Univer1: 'univer1',
    Univer2: 'univer2',
    Univer3: 'univer3',
    Univer4: 'univer4',
    Univer5: 'univer5',
    Univer6: 'univer6',
    UniverGradient1: 'univerGradient1',
    UniverGradient2: 'univerGradient2',
    UniverGradient3: 'univerGradient3',
    UniverGradient4: 'univerGradient4',
    UniverGradient5: 'univerGradient5',
    UniverGradient6: 'univerGradient6',
  },
  ChartTitlePositionEnum: { Top: 'top', Left: 'left', Right: 'right', Bottom: 'bottom', Hide: 'hide' },
  ChartTreemapParentLabelLayout: { Banner: 'banner', Overlapping: 'overlapping', None: 'none' },
  ChartTrendlineType: {
    exp: 'exponential',
    linear: 'linear',
    log: 'logarithmic',
    movingAvg: 'movingAvg',
    poly: 'polynomial',
    pow: 'power',
    Linear: 'linear',
    Exponential: 'exponential',
    Polynomial: 'polynomial',
    MovingAverage: 'movingAverage',
  },
  ChartVisualMapType: { Continuous: 'continuous', Piecewise: 'piecewise' },
  ChartWaterfallPointRole: { Change: 'change', Total: 'total' },
  ChartWaterfallStackTypeEnum: { Arrangement: 'arrangement', Stacked: 'stacked' },
  ChartWaterfallStyleTarget: { Positive: 'positive', Negative: 'negative', Subtotal: 'subtotal' },
  ChartWordCloudShapeEnum: {
    Cloud: 'cloud',
    Rect: 'rect',
    Circle: 'circle',
    Cardioid: 'cardioid',
    Heart: 'heart',
    Diamond: 'diamond',
    TriangleForward: 'triangle-forward',
    Triangle: 'triangle',
    Pentagon: 'pentagon',
    Star: 'star',
  },
} as const;

FEnum.extend(FSlidesEnumMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFSlidesEnumMixin {}
}
