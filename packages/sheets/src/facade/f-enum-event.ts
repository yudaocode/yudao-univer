import {
  ICommandService,
  type Injector,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { FEnum, FEventName, type FUniver, type IEventBase } from '@univerjs/core/facade';
import {
  AddOrUpdateSheetShapeCommand,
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
  ChartSourceOrientation,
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
  DateSystem,
  DimensionOutlineAxis,
  DimensionOutlineErrorReason,
  DocumentFlavor,
  DrawingType,
  ExchangeFormat,
  FilterSelectionMode,
  FormulaReferenceType,
  FormulaShapeResultStatus,
  ImageFillModeEnum,
  isFormulaErrorToken,
  ISheetTemplateService,
  PivotCallbackEnum,
  PivotCellStyleTypeEnum,
  PivotChartSourceKind,
  PivotDataFieldDataTypeEnum,
  PivotDataFieldSortOperatorEnum,
  PivotDataFieldSortTypeEnum,
  PivotDataFieldTypeEnum,
  PivotDateGroupFieldDateTypeEnum,
  PivotDateGroupingMode,
  PivotExcelDateGroupUnit,
  PivotFilterOperatorEnum,
  PivotFilterTypeEnum,
  PivotLayoutTypeEnum,
  PivotShowAsBaseItemTypeEnum,
  PivotShowAsTypeEnum,
  PivotSubtotalPositionEnum,
  PivotSubtotalTypeEnum,
  PivotTableChangeTypeEnum,
  PivotTableFiledAreaEnum,
  PivotTableValuePositionEnum,
  PivotViewCellValueTypeEnum,
  PositionTypeEnum,
  PrintAlign,
  PrintArea,
  PrintDirection,
  PrintFreeze,
  PrintHeaderFooter,
  PrintHeaderFooterSymbol,
  PrintPaperMargin,
  PrintPaperSize,
  PrintScale,
  RecordValueType,
  RemoveSheetShapeCommand,
  resolveShapeDisplayText,
  SectionType,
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
  ShapeTextWrapType,
  ShapeTypeEnum,
  SheetDrawingAnchorType,
  SlicerCacheCrossFilter,
  SlicerCacheSortOrder,
  SlicerChangedKind,
  SlicerControlKind,
  SlicerSourceKind,
  SlicerStyleType,
  SlicerTargetKind,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
  SparklineThemeTypeEnum,
  SparklineTypeEnum,
  TableColumnFilterTypeEnum,
  TableConditionTypeEnum,
  TableDateCompareTypeEnum,
  TableNumberCompareTypeEnum,
  TableStringCompareTypeEnum,
  TimelineLevel,
  TimelineStyleType,
} from '@yudaocode/univer-sheets';
import { instantiateProSheetShape, type FShape } from './f-shapes-pro';
import type { IFSheetFacadeHost } from './f-slicer-timeline-chart';

export interface IFSheetsProEnumMixin {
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
  ChartSourceOrientation: typeof ChartSourceOrientation;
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
  DateSystem: typeof DateSystem;
  DimensionOutlineAxis: typeof DimensionOutlineAxis;
  DimensionOutlineErrorReason: typeof DimensionOutlineErrorReason;
  DocumentFlavor: typeof DocumentFlavor;
  DrawingType: typeof DrawingType;
  ExchangeFormat: typeof ExchangeFormat;
  FilterSelectionMode: typeof FilterSelectionMode;
  FormulaReferenceType: typeof FormulaReferenceType;
  FormulaShapeResultStatus: typeof FormulaShapeResultStatus;
  ImageFillModeEnum: typeof ImageFillModeEnum;
  PivotCallbackEnum: typeof PivotCallbackEnum;
  PivotCellStyleTypeEnum: typeof PivotCellStyleTypeEnum;
  PivotChartSourceKind: typeof PivotChartSourceKind;
  PivotDataFieldDataTypeEnum: typeof PivotDataFieldDataTypeEnum;
  PivotDataFieldSortOperatorEnum: typeof PivotDataFieldSortOperatorEnum;
  PivotDataFieldSortTypeEnum: typeof PivotDataFieldSortTypeEnum;
  PivotDataFieldTypeEnum: typeof PivotDataFieldTypeEnum;
  PivotDateGroupFieldDateTypeEnum: typeof PivotDateGroupFieldDateTypeEnum;
  PivotDateGroupingMode: typeof PivotDateGroupingMode;
  PivotExcelDateGroupUnit: typeof PivotExcelDateGroupUnit;
  PivotFilterOperatorEnum: typeof PivotFilterOperatorEnum;
  PivotFilterTypeEnum: typeof PivotFilterTypeEnum;
  PivotLayoutTypeEnum: typeof PivotLayoutTypeEnum;
  PivotShowAsBaseItemTypeEnum: typeof PivotShowAsBaseItemTypeEnum;
  PivotShowAsTypeEnum: typeof PivotShowAsTypeEnum;
  PivotSubtotalPositionEnum: typeof PivotSubtotalPositionEnum;
  PivotSubtotalTypeEnum: typeof PivotSubtotalTypeEnum;
  PivotTableChangeTypeEnum: typeof PivotTableChangeTypeEnum;
  PivotTableFiledAreaEnum: typeof PivotTableFiledAreaEnum;
  PivotTableValuePositionEnum: typeof PivotTableValuePositionEnum;
  PivotViewCellValueTypeEnum: typeof PivotViewCellValueTypeEnum;
  PositionTypeEnum: typeof PositionTypeEnum;
  PrintAlign: typeof PrintAlign;
  PrintArea: typeof PrintArea;
  PrintDirection: typeof PrintDirection;
  PrintFreeze: typeof PrintFreeze;
  PrintHeaderFooter: typeof PrintHeaderFooter;
  PrintHeaderFooterSymbol: typeof PrintHeaderFooterSymbol;
  PrintPaperMargin: typeof PrintPaperMargin;
  PrintPaperSize: typeof PrintPaperSize;
  PrintScale: typeof PrintScale;
  RecordValueType: typeof RecordValueType;
  SectionType: typeof SectionType;
  ShapeArrowSizeEnum: typeof ShapeArrowSizeEnum;
  ShapeArrowTypeEnum: typeof ShapeArrowTypeEnum;
  ShapeBevelPresetEnum: typeof ShapeBevelPresetEnum;
  ShapeCameraPresetEnum: typeof ShapeCameraPresetEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeGradientTypeEnum: typeof ShapeGradientTypeEnum;
  ShapeImageFillModeEnum: typeof ShapeImageFillModeEnum;
  ShapeImageSourceTypeEnum: typeof ShapeImageSourceTypeEnum;
  ShapeLightRigDirectionEnum: typeof ShapeLightRigDirectionEnum;
  ShapeLightRigPresetEnum: typeof ShapeLightRigPresetEnum;
  ShapeLineCapEnum: typeof ShapeLineCapEnum;
  ShapeLineDashEnum: typeof ShapeLineDashEnum;
  ShapeLineJoinEnum: typeof ShapeLineJoinEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ShapeMaterialPresetEnum: typeof ShapeMaterialPresetEnum;
  ShapeOperatorEnum: typeof ShapeOperatorEnum;
  ShapeSketchTypeEnum: typeof ShapeSketchTypeEnum;
  ShapeTextAutoFitType: typeof ShapeTextAutoFitType;
  ShapeTextDirection: typeof ShapeTextDirection;
  ShapeTextWrapType: typeof ShapeTextWrapType;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  SheetDrawingAnchorType: typeof SheetDrawingAnchorType;
  SlicerCacheCrossFilter: typeof SlicerCacheCrossFilter;
  SlicerCacheSortOrder: typeof SlicerCacheSortOrder;
  SlicerChangedKind: typeof SlicerChangedKind;
  SlicerControlKind: typeof SlicerControlKind;
  SlicerSourceKind: typeof SlicerSourceKind;
  SlicerStyleType: typeof SlicerStyleType;
  SlicerTargetKind: typeof SlicerTargetKind;
  SmartArtCategoryEnum: typeof SmartArtCategoryEnum;
  SmartArtDirectionEnum: typeof SmartArtDirectionEnum;
  SmartArtInsertPositionEnum: typeof SmartArtInsertPositionEnum;
  SmartArtNodeRoleEnum: typeof SmartArtNodeRoleEnum;
  SmartArtTextFontSizeModeEnum: typeof SmartArtTextFontSizeModeEnum;
  SparklineThemeTypeEnum: typeof SparklineThemeTypeEnum;
  SparklineTypeEnum: typeof SparklineTypeEnum;
  TableColumnFilterTypeEnum: typeof TableColumnFilterTypeEnum;
  TableConditionTypeEnum: typeof TableConditionTypeEnum;
  TableDateCompareTypeEnum: typeof TableDateCompareTypeEnum;
  TableNumberCompareTypeEnum: typeof TableNumberCompareTypeEnum;
  TableStringCompareTypeEnum: typeof TableStringCompareTypeEnum;
  TimelineLevel: typeof TimelineLevel;
  TimelineStyleType: typeof TimelineStyleType;
}

export class FSheetsProEnumMixin extends FEnum implements IFSheetsProEnumMixin {
  override get ChartAggregationTarget() { return ChartAggregationTarget; }
  override get ChartAllSeriesStyleTarget() { return ChartAllSeriesStyleTarget; }
  override get ChartAppearanceTarget() { return ChartAppearanceTarget; }
  override get ChartAreaLineStyle() { return ChartAreaLineStyle; }
  override get ChartAxisName() { return ChartAxisName; }
  override get ChartAxisPointerTarget() { return ChartAxisPointerTarget; }
  override get ChartAxisTarget() { return ChartAxisTarget; }
  override get ChartAxisTickPosition() { return ChartAxisTickPosition; }
  override get ChartChordFocusMode() { return ChartChordFocusMode; }
  override get ChartChordLabelPosition() { return ChartChordLabelPosition; }
  override get ChartChordRibbonColorMode() { return ChartChordRibbonColorMode; }
  override get ChartGaugeMode() { return ChartGaugeMode; }
  override get ChartGaugePointerShape() { return ChartGaugePointerShape; }
  override get ChartInvalidValueType() { return ChartInvalidValueType; }
  override get ChartLabelAlignEnum() { return ChartLabelAlignEnum; }
  override get ChartLegendPositionEnum() { return ChartLegendPositionEnum; }
  override get ChartLinePointShape() { return ChartLinePointShape; }
  override get ChartMarkLineLabelPosition() { return ChartMarkLineLabelPosition; }
  override get ChartPieLabelPosition() { return ChartPieLabelPosition; }
  override get ChartPieSecondaryPlotType() { return ChartPieSecondaryPlotType; }
  override get ChartRadarShape() { return ChartRadarShape; }
  override get ChartRelationChartLayoutEnum() { return ChartRelationChartLayoutEnum; }
  override get ChartSelectModeEnum() { return ChartSelectModeEnum; }
  override get ChartSemanticAxis() { return ChartSemanticAxis; }
  override get ChartSeriesAxis() { return ChartSeriesAxis; }
  override get ChartSeriesClearTarget() { return ChartSeriesClearTarget; }
  override get ChartSeriesLabelPosition() { return ChartSeriesLabelPosition; }
  override get ChartSeriesTypeString() { return ChartSeriesTypeString; }
  override get ChartSourceOrientation() { return ChartSourceOrientation; }
  override get ChartSunburstLabelPosition() { return ChartSunburstLabelPosition; }
  override get ChartThemeName() { return ChartThemeName; }
  override get ChartTitlePositionEnum() { return ChartTitlePositionEnum; }
  override get ChartTreemapParentLabelLayout() { return ChartTreemapParentLabelLayout; }
  override get ChartTrendlineType() { return ChartTrendlineType; }
  override get ChartTypeString() { return ChartTypeString; }
  override get ChartVisualMapType() { return ChartVisualMapType; }
  override get ChartWaterfallPointRole() { return ChartWaterfallPointRole; }
  override get ChartWaterfallStackTypeEnum() { return ChartWaterfallStackTypeEnum; }
  override get ChartWaterfallStyleTarget() { return ChartWaterfallStyleTarget; }
  override get ChartWordCloudShapeEnum() { return ChartWordCloudShapeEnum; }
  override get ColumnSeparatorType() { return ColumnSeparatorType; }
  override get DateSystem() { return DateSystem; }
  override get DimensionOutlineAxis() { return DimensionOutlineAxis; }
  override get DimensionOutlineErrorReason() { return DimensionOutlineErrorReason; }
  override get DocumentFlavor() { return DocumentFlavor; }
  override get DrawingType() { return DrawingType; }
  override get ExchangeFormat() { return ExchangeFormat; }
  override get FilterSelectionMode() { return FilterSelectionMode; }
  override get FormulaReferenceType() { return FormulaReferenceType; }
  override get FormulaShapeResultStatus() { return FormulaShapeResultStatus; }
  override get ImageFillModeEnum() { return ImageFillModeEnum; }
  override get PivotCallbackEnum() { return PivotCallbackEnum; }
  override get PivotCellStyleTypeEnum() { return PivotCellStyleTypeEnum; }
  override get PivotChartSourceKind() { return PivotChartSourceKind; }
  override get PivotDataFieldDataTypeEnum() { return PivotDataFieldDataTypeEnum; }
  override get PivotDataFieldSortOperatorEnum() { return PivotDataFieldSortOperatorEnum; }
  override get PivotDataFieldSortTypeEnum() { return PivotDataFieldSortTypeEnum; }
  override get PivotDataFieldTypeEnum() { return PivotDataFieldTypeEnum; }
  override get PivotDateGroupFieldDateTypeEnum() { return PivotDateGroupFieldDateTypeEnum; }
  override get PivotDateGroupingMode() { return PivotDateGroupingMode; }
  override get PivotExcelDateGroupUnit() { return PivotExcelDateGroupUnit; }
  override get PivotFilterOperatorEnum() { return PivotFilterOperatorEnum; }
  override get PivotFilterTypeEnum() { return PivotFilterTypeEnum; }
  override get PivotLayoutTypeEnum() { return PivotLayoutTypeEnum; }
  override get PivotShowAsBaseItemTypeEnum() { return PivotShowAsBaseItemTypeEnum; }
  override get PivotShowAsTypeEnum() { return PivotShowAsTypeEnum; }
  override get PivotSubtotalPositionEnum() { return PivotSubtotalPositionEnum; }
  override get PivotSubtotalTypeEnum() { return PivotSubtotalTypeEnum; }
  override get PivotTableChangeTypeEnum() { return PivotTableChangeTypeEnum; }
  override get PivotTableFiledAreaEnum() { return PivotTableFiledAreaEnum; }
  override get PivotTableValuePositionEnum() { return PivotTableValuePositionEnum; }
  override get PivotViewCellValueTypeEnum() { return PivotViewCellValueTypeEnum; }
  override get PositionTypeEnum() { return PositionTypeEnum; }
  override get PrintAlign() { return PrintAlign; }
  override get PrintArea() { return PrintArea; }
  override get PrintDirection() { return PrintDirection; }
  override get PrintFreeze() { return PrintFreeze; }
  override get PrintHeaderFooter() { return PrintHeaderFooter; }
  override get PrintHeaderFooterSymbol() { return PrintHeaderFooterSymbol; }
  override get PrintPaperMargin() { return PrintPaperMargin; }
  override get PrintPaperSize() { return PrintPaperSize; }
  override get PrintScale() { return PrintScale; }
  override get RecordValueType() { return RecordValueType; }
  override get SectionType() { return SectionType; }
  override get ShapeArrowSizeEnum() { return ShapeArrowSizeEnum; }
  override get ShapeArrowTypeEnum() { return ShapeArrowTypeEnum; }
  override get ShapeBevelPresetEnum() { return ShapeBevelPresetEnum; }
  override get ShapeCameraPresetEnum() { return ShapeCameraPresetEnum; }
  override get ShapeFillEnum() { return ShapeFillEnum; }
  override get ShapeGradientTypeEnum() { return ShapeGradientTypeEnum; }
  override get ShapeImageFillModeEnum() { return ShapeImageFillModeEnum; }
  override get ShapeImageSourceTypeEnum() { return ShapeImageSourceTypeEnum; }
  override get ShapeLightRigDirectionEnum() { return ShapeLightRigDirectionEnum; }
  override get ShapeLightRigPresetEnum() { return ShapeLightRigPresetEnum; }
  override get ShapeLineCapEnum() { return ShapeLineCapEnum; }
  override get ShapeLineDashEnum() { return ShapeLineDashEnum; }
  override get ShapeLineJoinEnum() { return ShapeLineJoinEnum; }
  override get ShapeLineTypeEnum() { return ShapeLineTypeEnum; }
  override get ShapeMaterialPresetEnum() { return ShapeMaterialPresetEnum; }
  override get ShapeOperatorEnum() { return ShapeOperatorEnum; }
  override get ShapeSketchTypeEnum() { return ShapeSketchTypeEnum; }
  override get ShapeTextAutoFitType() { return ShapeTextAutoFitType; }
  override get ShapeTextDirection() { return ShapeTextDirection; }
  override get ShapeTextWrapType() { return ShapeTextWrapType; }
  override get ShapeTypeEnum() { return ShapeTypeEnum; }
  override get SheetDrawingAnchorType() { return SheetDrawingAnchorType; }
  override get SlicerCacheCrossFilter() { return SlicerCacheCrossFilter; }
  override get SlicerCacheSortOrder() { return SlicerCacheSortOrder; }
  override get SlicerChangedKind() { return SlicerChangedKind; }
  override get SlicerControlKind() { return SlicerControlKind; }
  override get SlicerSourceKind() { return SlicerSourceKind; }
  override get SlicerStyleType() { return SlicerStyleType; }
  override get SlicerTargetKind() { return SlicerTargetKind; }
  override get SmartArtCategoryEnum() { return SmartArtCategoryEnum; }
  override get SmartArtDirectionEnum() { return SmartArtDirectionEnum; }
  override get SmartArtInsertPositionEnum() { return SmartArtInsertPositionEnum; }
  override get SmartArtNodeRoleEnum() { return SmartArtNodeRoleEnum; }
  override get SmartArtTextFontSizeModeEnum() { return SmartArtTextFontSizeModeEnum; }
  override get SparklineThemeTypeEnum() { return SparklineThemeTypeEnum; }
  override get SparklineTypeEnum() { return SparklineTypeEnum; }
  override get TableColumnFilterTypeEnum() { return TableColumnFilterTypeEnum; }
  override get TableConditionTypeEnum() { return TableConditionTypeEnum; }
  override get TableDateCompareTypeEnum() { return TableDateCompareTypeEnum; }
  override get TableNumberCompareTypeEnum() { return TableNumberCompareTypeEnum; }
  override get TableStringCompareTypeEnum() { return TableStringCompareTypeEnum; }
  override get TimelineLevel() { return TimelineLevel; }
  override get TimelineStyleType() { return TimelineStyleType; }
}

FEnum.extend(FSheetsProEnumMixin);
(FEnum as unknown as { _instance: FEnum | null })._instance = null;

// ============================================================================
// Pro Event Names & Payloads
// ============================================================================

export interface IPivotTargetCellEventInfo {
  unitId: string;
  subUnitId: string;
  sheetName: string;
  row: number;
  column: number;
  col?: number;
}

export interface IPivotTableAddEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  pivotTableId?: string;
  positionType?: PositionTypeEnum | string;
  targetCellInfo?: IPivotTargetCellEventInfo;
  [key: string]: unknown;
}

export interface IPivotTableMoveEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  pivotTableId: string;
  targetCellInfo?: IPivotTargetCellEventInfo;
  originTargetInfo?: IPivotTargetCellEventInfo;
  [key: string]: unknown;
}

export interface IPivotTableLifecycleEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  pivotTableId: string;
  fieldId?: string;
  area?: PivotTableFiledAreaEnum;
  index?: number;
  value?: unknown;
  [key: string]: unknown;
}

export interface IPivotChartEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  pivotChartId: string;
  kind?: 'definition' | 'drawing';
  change?: unknown;
  state?: unknown;
  result?: unknown;
  [key: string]: unknown;
}

export interface ISheetChartEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  chartId: string;
  [key: string]: unknown;
}

export interface ISheetPrintOpenEventParams extends IEventBase {
  unitId?: string;
  workbook?: unknown;
  worksheet?: unknown;
  [key: string]: unknown;
}

export interface ISheetPrintConfigEventParams extends IEventBase {
  unitId?: string;
  layoutConfig?: Record<string, unknown>;
  renderConfig?: Record<string, unknown>;
  [key: string]: unknown;
}

export interface ISlicerTimelineEventParams extends IEventBase {
  unitId: string;
  subUnitId: string;
  viewId: string;
  drawingId?: string;
  cacheId?: string;
  kind?: SlicerChangedKind | string;
  change?: unknown;
  [key: string]: unknown;
}

export interface ISheetSparklineChangedEventParams extends IEventBase {
  unitId?: string;
  subUnitId?: string;
  workbook?: unknown;
  worksheet?: unknown;
  sparklines?: unknown[];
  [key: string]: unknown;
}

export interface IShapeRef {
  unitId: string;
  subUnitId: string;
  shapeId: string;
}

export interface IFormulaShapeResult {
  status: FormulaShapeResultStatus;
  value: unknown;
  displayText: string;
}

export interface IFormulaShapeResultChangedEventParams extends IEventBase {
  unitId: string;
  subUnitId: string;
  shapeId: string;
  shape: FShape;
  shapeRef: IShapeRef;
  formula: string;
  previousDisplayText?: string;
  displayText: string;
  previousText?: string;
  text: string;
  result: IFormulaShapeResult;
  previousResult: IFormulaShapeResult;
  [key: string]: unknown;
}

export interface IFSheetsProEventNameMixin {
  readonly ChartAdded: 'ChartAdded';
  readonly ChartChanged: 'ChartChanged';
  readonly ChartRemoved: 'ChartRemoved';
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
  readonly BeforePivotTableAdd: 'BeforePivotTableAdd';
  readonly PivotTableAdded: 'PivotTableAdded';
  readonly BeforePivotTableMove: 'BeforePivotTableMove';
  readonly PivotTableMoved: 'PivotTableMoved';
  readonly PivotTableRendered: 'PivotTableRendered';
  readonly BeforePivotTableRemove: 'BeforePivotTableRemove';
  readonly PivotTableRemoved: 'PivotTableRemoved';
  readonly BeforePivotTableAddField: 'BeforePivotTableAddField';
  readonly PivotTableAddedField: 'PivotTableAddedField';
  readonly PivotTableFieldAdded: 'PivotTableFieldAdded';
  readonly PivotTableFieldChanged: 'PivotTableFieldChanged';
  readonly BeforePivotTableRemoveField: 'BeforePivotTableRemoveField';
  readonly PivotTableRemovedField: 'PivotTableRemovedField';
  readonly PivotTableFieldRemoved: 'PivotTableFieldRemoved';
  readonly BeforePivotTableRenameField: 'BeforePivotTableRenameField';
  readonly PivotTableRenamedField: 'PivotTableRenamedField';
  readonly PivotTableFieldMoved: 'PivotTableFieldMoved';
  readonly PivotTableFieldCollapseChanged: 'PivotTableFieldCollapseChanged';
  readonly PivotTableFieldFilterChanged: 'PivotTableFieldFilterChanged';
  readonly PivotTableFieldSortChanged: 'PivotTableFieldSortChanged';
  readonly PivotTableFieldSettingChanged: 'PivotTableFieldSettingChanged';
  readonly PivotTableValuePositionChanged: 'PivotTableValuePositionChanged';
  readonly PivotChartAdded: 'PivotChartAdded';
  readonly PivotChartChanged: 'PivotChartChanged';
  readonly PivotChartDataStateChanged: 'PivotChartDataStateChanged';
  readonly PivotChartRemoved: 'PivotChartRemoved';
  readonly PivotChartRendered: 'PivotChartRendered';
  readonly BeforeSheetPrintOpen: 'BeforeSheetPrintOpen';
  readonly SheetPrintOpen: 'SheetPrintOpen';
  readonly BeforeSheetPrintConfirm: 'BeforeSheetPrintConfirm';
  readonly SheetPrintConfirmed: 'SheetPrintConfirmed';
  readonly BeforeSheetPrintCanceled: 'BeforeSheetPrintCanceled';
  readonly SheetPrintCanceled: 'SheetPrintCanceled';
  readonly SlicerAdded: 'SlicerAdded';
  readonly SlicerChanged: 'SlicerChanged';
  readonly SlicerRemoved: 'SlicerRemoved';
  readonly TimelineAdded: 'TimelineAdded';
  readonly TimelineChanged: 'TimelineChanged';
  readonly TimelineRemoved: 'TimelineRemoved';
  readonly SheetSparklineChanged: 'SheetSparklineChanged';
}

export interface ISheetsProEventParamConfig {
  ChartAdded: ISheetChartEventParams;
  ChartChanged: ISheetChartEventParams;
  ChartRemoved: ISheetChartEventParams;
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
  BeforePivotTableAdd: IPivotTableAddEventParams;
  PivotTableAdded: IPivotTableAddEventParams;
  BeforePivotTableMove: IPivotTableMoveEventParams;
  PivotTableMoved: IPivotTableMoveEventParams;
  PivotTableRendered: IPivotTableLifecycleEventParams;
  BeforePivotTableRemove: IPivotTableLifecycleEventParams;
  PivotTableRemoved: IPivotTableLifecycleEventParams;
  BeforePivotTableAddField: IPivotTableLifecycleEventParams;
  PivotTableAddedField: IPivotTableLifecycleEventParams;
  PivotTableFieldAdded: IPivotTableLifecycleEventParams;
  PivotTableFieldChanged: IPivotTableLifecycleEventParams;
  BeforePivotTableRemoveField: IPivotTableLifecycleEventParams;
  PivotTableRemovedField: IPivotTableLifecycleEventParams;
  PivotTableFieldRemoved: IPivotTableLifecycleEventParams;
  BeforePivotTableRenameField: IPivotTableLifecycleEventParams;
  PivotTableRenamedField: IPivotTableLifecycleEventParams;
  PivotTableFieldMoved: IPivotTableLifecycleEventParams;
  PivotTableFieldCollapseChanged: IPivotTableLifecycleEventParams;
  PivotTableFieldFilterChanged: IPivotTableLifecycleEventParams;
  PivotTableFieldSortChanged: IPivotTableLifecycleEventParams;
  PivotTableFieldSettingChanged: IPivotTableLifecycleEventParams;
  PivotTableValuePositionChanged: IPivotTableLifecycleEventParams;
  PivotChartAdded: IPivotChartEventParams;
  PivotChartChanged: IPivotChartEventParams;
  PivotChartDataStateChanged: IPivotChartEventParams;
  PivotChartRemoved: IPivotChartEventParams;
  PivotChartRendered: IPivotChartEventParams;
  BeforeSheetPrintOpen: ISheetPrintOpenEventParams;
  SheetPrintOpen: ISheetPrintOpenEventParams;
  BeforeSheetPrintConfirm: ISheetPrintConfigEventParams;
  SheetPrintConfirmed: ISheetPrintConfigEventParams;
  BeforeSheetPrintCanceled: ISheetPrintConfigEventParams;
  SheetPrintCanceled: ISheetPrintConfigEventParams;
  SlicerAdded: ISlicerTimelineEventParams;
  SlicerChanged: ISlicerTimelineEventParams;
  SlicerRemoved: ISlicerTimelineEventParams;
  TimelineAdded: ISlicerTimelineEventParams;
  TimelineChanged: ISlicerTimelineEventParams;
  TimelineRemoved: ISlicerTimelineEventParams;
  SheetSparklineChanged: ISheetSparklineChangedEventParams;
}

export class FSheetsProEventNameMixin extends FEventName implements IFSheetsProEventNameMixin {
  override get ChartAdded(): 'ChartAdded' { return 'ChartAdded'; }
  override get ChartChanged(): 'ChartChanged' { return 'ChartChanged'; }
  override get ChartRemoved(): 'ChartRemoved' { return 'ChartRemoved'; }
  override get BeforePivotTableAdd(): 'BeforePivotTableAdd' { return 'BeforePivotTableAdd'; }
  override get PivotTableAdded(): 'PivotTableAdded' { return 'PivotTableAdded'; }
  override get BeforePivotTableMove(): 'BeforePivotTableMove' { return 'BeforePivotTableMove'; }
  override get PivotTableMoved(): 'PivotTableMoved' { return 'PivotTableMoved'; }
  override get PivotTableRendered(): 'PivotTableRendered' { return 'PivotTableRendered'; }
  override get BeforePivotTableRemove(): 'BeforePivotTableRemove' { return 'BeforePivotTableRemove'; }
  override get PivotTableRemoved(): 'PivotTableRemoved' { return 'PivotTableRemoved'; }
  override get BeforePivotTableAddField(): 'BeforePivotTableAddField' { return 'BeforePivotTableAddField'; }
  override get PivotTableAddedField(): 'PivotTableAddedField' { return 'PivotTableAddedField'; }
  override get PivotTableFieldAdded(): 'PivotTableFieldAdded' { return 'PivotTableFieldAdded'; }
  override get PivotTableFieldChanged(): 'PivotTableFieldChanged' { return 'PivotTableFieldChanged'; }
  override get BeforePivotTableRemoveField(): 'BeforePivotTableRemoveField' { return 'BeforePivotTableRemoveField'; }
  override get PivotTableRemovedField(): 'PivotTableRemovedField' { return 'PivotTableRemovedField'; }
  override get PivotTableFieldRemoved(): 'PivotTableFieldRemoved' { return 'PivotTableFieldRemoved'; }
  override get BeforePivotTableRenameField(): 'BeforePivotTableRenameField' { return 'BeforePivotTableRenameField'; }
  override get PivotTableRenamedField(): 'PivotTableRenamedField' { return 'PivotTableRenamedField'; }
  override get PivotTableFieldMoved(): 'PivotTableFieldMoved' { return 'PivotTableFieldMoved'; }
  override get PivotTableFieldCollapseChanged(): 'PivotTableFieldCollapseChanged' { return 'PivotTableFieldCollapseChanged'; }
  override get PivotTableFieldFilterChanged(): 'PivotTableFieldFilterChanged' { return 'PivotTableFieldFilterChanged'; }
  override get PivotTableFieldSortChanged(): 'PivotTableFieldSortChanged' { return 'PivotTableFieldSortChanged'; }
  override get PivotTableFieldSettingChanged(): 'PivotTableFieldSettingChanged' { return 'PivotTableFieldSettingChanged'; }
  override get PivotTableValuePositionChanged(): 'PivotTableValuePositionChanged' { return 'PivotTableValuePositionChanged'; }
  override get PivotChartAdded(): 'PivotChartAdded' { return 'PivotChartAdded'; }
  override get PivotChartChanged(): 'PivotChartChanged' { return 'PivotChartChanged'; }
  override get PivotChartDataStateChanged(): 'PivotChartDataStateChanged' { return 'PivotChartDataStateChanged'; }
  override get PivotChartRemoved(): 'PivotChartRemoved' { return 'PivotChartRemoved'; }
  override get PivotChartRendered(): 'PivotChartRendered' { return 'PivotChartRendered'; }
  override get BeforeSheetPrintOpen(): 'BeforeSheetPrintOpen' { return 'BeforeSheetPrintOpen'; }
  override get SheetPrintOpen(): 'SheetPrintOpen' { return 'SheetPrintOpen'; }
  override get BeforeSheetPrintConfirm(): 'BeforeSheetPrintConfirm' { return 'BeforeSheetPrintConfirm'; }
  override get SheetPrintConfirmed(): 'SheetPrintConfirmed' { return 'SheetPrintConfirmed'; }
  override get BeforeSheetPrintCanceled(): 'BeforeSheetPrintCanceled' { return 'BeforeSheetPrintCanceled'; }
  override get SheetPrintCanceled(): 'SheetPrintCanceled' { return 'SheetPrintCanceled'; }
  override get SlicerAdded(): 'SlicerAdded' { return 'SlicerAdded'; }
  override get SlicerChanged(): 'SlicerChanged' { return 'SlicerChanged'; }
  override get SlicerRemoved(): 'SlicerRemoved' { return 'SlicerRemoved'; }
  override get TimelineAdded(): 'TimelineAdded' { return 'TimelineAdded'; }
  override get TimelineChanged(): 'TimelineChanged' { return 'TimelineChanged'; }
  override get TimelineRemoved(): 'TimelineRemoved' { return 'TimelineRemoved'; }
  override get SheetSparklineChanged(): 'SheetSparklineChanged' { return 'SheetSparklineChanged'; }
  override get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' { return 'FormulaShapeResultChanged' as const; }
}

FEventName.extend(FSheetsProEventNameMixin);
(FEventName as unknown as { _instance: FEventName | null })._instance = null;

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFSheetsProEnumMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFSheetsProEventNameMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface IEventParamConfig extends ISheetsProEventParamConfig {}
}

// ============================================================================
// Injector-scoped FUniver Event Dispatcher
// ============================================================================

const FUNIVER_EVENT_TARGETS = new WeakMap<Injector, Set<FUniver>>();
const FORMULA_SHAPE_WATCHERS = new WeakSet<Injector>();

function buildFormulaShapeResultPayload(displayText: string): IFormulaShapeResult {
  if (!displayText) {
    return { status: FormulaShapeResultStatus.EMPTY, value: null, displayText: '' };
  }
  if (isFormulaErrorToken(displayText)) {
    return { status: FormulaShapeResultStatus.ERROR, value: displayText, displayText };
  }
  const directNum = Number(displayText);
  if (!Number.isNaN(directNum) && displayText.trim() !== '') {
    return {
      status: FormulaShapeResultStatus.SUCCESS,
      value: directNum,
      displayText,
    };
  }
  const strippedCurrency = displayText
    .trim()
    .replace(/^[$\u00A5\u20AC\u00A3]\s*/, '')
    .replace(/,/g, '');
  const formattedNum =
    strippedCurrency !== '' && /^-?\d+(?:\.\d+)?$/.test(strippedCurrency)
      ? Number(strippedCurrency)
      : Number.NaN;
  const value = !Number.isNaN(formattedNum) ? formattedNum : displayText;
  return {
    status: FormulaShapeResultStatus.SUCCESS,
    value,
    displayText,
  };
}

function createFormulaShapeHost(
  wb: Workbook,
  injector: Injector,
  commandService: ICommandService
): IFSheetFacadeHost {
  return {
    getId: () => wb.getUnitId(),
    getWorkbook: () => wb,
    getInjector: () => injector,
    getCommandService: () => commandService,
  };
}

function attachFormulaShapeResultWatcher(injector: Injector, api: FUniver): void {
  if (FORMULA_SHAPE_WATCHERS.has(injector)) return;
  FORMULA_SHAPE_WATCHERS.add(injector);

  try {
    if (!injector.has(ICommandService) || !injector.has(IUniverInstanceService)) {
      return;
    }
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);
    const displayCache = new Map<string, string>();

    const evaluateUnitFormulaShapes = (wb: Workbook, emitChanges: boolean) => {
      if (!injector.has(ISheetTemplateService)) return;
      const tplSvc = injector.get(ISheetTemplateService);
      const unitId = wb.getUnitId();
      const shapes = tplSvc.getShapes(unitId);
      if (!shapes || shapes.length === 0) return;

      for (const sh of shapes) {
        const fbFormula = (sh.shapeData as { formulaBinding?: { formula?: string } } | undefined)
          ?.formulaBinding?.formula;
        const formula = sh.formula ?? fbFormula;
        const cacheKey = `${unitId}::${sh.id}`;
        if (!formula) {
          displayCache.delete(cacheKey);
          continue;
        }
        const sheet =
          wb.getSheetBySheetId(sh.sheetId) ??
          wb.getSheetBySheetName(sh.sheetId) ??
          wb.getActiveSheet() ??
          wb.getSheets()[0];
        const nextText = sheet ? resolveShapeDisplayText(sheet.getConfig(), sh) : (sh.text ?? '');
        const prevText = displayCache.get(cacheKey);
        displayCache.set(cacheKey, nextText);
        if (emitChanges && (prevText === undefined || prevText !== nextText)) {
          const host = createFormulaShapeHost(wb, injector, commandService);
          const shapeFacade = instantiateProSheetShape(host, sh);
          const subUnitId = sh.sheetId || sheet?.getSheetId() || '';
          fireSheetsProEvent(injector, 'FormulaShapeResultChanged', {
            unitId,
            subUnitId,
            shapeId: sh.id,
            shape: shapeFacade,
            shapeRef: {
              unitId,
              subUnitId,
              shapeId: sh.id,
            },
            formula,
            ...(prevText !== undefined
              ? { previousDisplayText: prevText, previousText: prevText }
              : {}),
            displayText: nextText,
            text: nextText,
            result: buildFormulaShapeResultPayload(nextText),
            previousResult: buildFormulaShapeResultPayload(prevText ?? ''),
          });
        }
      }
    };

    const resolveTargetWorkbooks = (params?: Record<string, unknown>): Workbook[] => {
      const explicitId = typeof params?.unitId === 'string' ? params.unitId : undefined;
      if (explicitId) {
        const direct = instanceService.getUnit<Workbook>(
          explicitId,
          UniverInstanceType.UNIVER_SHEET
        );
        return direct ? [direct] : [];
      }
      const all = instanceService.getAllUnitsForType<Workbook>(UniverInstanceType.UNIVER_SHEET);
      if (all && all.length > 0) return all;
      const cur = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
      return cur ? [cur] : [];
    };

    const beforeDisp = commandService.beforeCommandExecuted((info) => {
      if (info.id === 'sheet.operation.set-selections') return;
      for (const wb of resolveTargetWorkbooks(info.params as Record<string, unknown> | undefined)) {
        evaluateUnitFormulaShapes(wb, false);
      }
    });

    const afterDisp = commandService.onCommandExecuted((info) => {
      if (info.id === 'sheet.operation.set-selections') return;
      const params = (info.params ?? {}) as Record<string, unknown>;
      if (info.id === RemoveSheetShapeCommand.id && typeof params.shapeId === 'string') {
        for (const wb of resolveTargetWorkbooks(params)) {
          displayCache.delete(`${wb.getUnitId()}::${params.shapeId}`);
        }
        return;
      }
      const isAddOrUpdateShape = info.id === AddOrUpdateSheetShapeCommand.id;
      for (const wb of resolveTargetWorkbooks(params)) {
        if (isAddOrUpdateShape) {
          const shapeParam = params.shape as {
            id?: string;
            sheetId?: string;
            formula?: string;
            shapeData?: { formulaBinding?: { formula?: string } };
          } | undefined;
          const formula = shapeParam?.formula ?? shapeParam?.shapeData?.formulaBinding?.formula;
          if (shapeParam?.id && formula && injector.has(ISheetTemplateService)) {
            const tplSvc = injector.get(ISheetTemplateService);
            const cacheKey = `${wb.getUnitId()}::${shapeParam.id}`;
            if (!displayCache.has(cacheKey)) {
              const live = tplSvc.getShapes(wb.getUnitId()).find((s) => s.id === shapeParam.id);
              if (live) {
                const sheet =
                  wb.getSheetBySheetId(live.sheetId) ??
                  wb.getActiveSheet() ??
                  wb.getSheets()[0];
                const nextText = sheet ? resolveShapeDisplayText(sheet.getConfig(), live) : '';
                displayCache.set(cacheKey, nextText);
                const host = createFormulaShapeHost(wb, injector, commandService);
                const shapeFacade = instantiateProSheetShape(host, live);
                const subUnitId = live.sheetId || sheet?.getSheetId() || '';
                fireSheetsProEvent(injector, 'FormulaShapeResultChanged', {
                  unitId: wb.getUnitId(),
                  subUnitId,
                  shapeId: live.id,
                  shape: shapeFacade,
                  shapeRef: {
                    unitId: wb.getUnitId(),
                    subUnitId,
                    shapeId: live.id,
                  },
                  formula,
                  displayText: nextText,
                  text: nextText,
                  result: buildFormulaShapeResultPayload(nextText),
                  previousResult: buildFormulaShapeResultPayload(''),
                });
                continue;
              }
            }
          }
        }
        evaluateUnitFormulaShapes(wb, true);
      }
    });

    api.disposeWithMe(beforeDisp);
    api.disposeWithMe(afterDisp);
  } catch {
    // Ignore in bare test harnesses without full DI bindings
  }
}

export function registerFacadeInstanceForEvents(injector: Injector, api: FUniver): void {
  let set = FUNIVER_EVENT_TARGETS.get(injector);
  if (!set) {
    set = new Set<FUniver>();
    FUNIVER_EVENT_TARGETS.set(injector, set);
  }
  set.add(api);
  attachFormulaShapeResultWatcher(injector, api);
  api.disposeWithMe({
    dispose: () => {
      set?.delete(api);
    },
  });
}

export function fireSheetsProEvent<K extends keyof ISheetsProEventParamConfig>(
  injector: Injector | undefined,
  eventName: K,
  params: ISheetsProEventParamConfig[K]
): boolean {
  if (!injector) return Boolean(params.cancel);
  const targets = FUNIVER_EVENT_TARGETS.get(injector);
  if (!targets || targets.size === 0) return Boolean(params.cancel);
  for (const api of targets) {
    api.fireEvent(eventName as any, params as any);
  }
  return Boolean(params.cancel);
}
