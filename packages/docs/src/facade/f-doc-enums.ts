import {
  DashStyleType as CoreDashStyleType,
  ListGlyphType,
  PositionedObjectLayoutType,
  PresetListType,
} from '@univerjs/core';
import { FEnum } from '@univerjs/core/facade';

export enum DocsChartInsertAnchorKind {
  Selection = 'selection',
  BodyOffset = 'bodyOffset',
  Paragraph = 'paragraph',
  TextRange = 'textRange',
}

export const DocsChartLayoutType = {
  INLINE: PositionedObjectLayoutType.INLINE,
  WRAP_NONE: PositionedObjectLayoutType.WRAP_NONE,
  WRAP_POLYGON: PositionedObjectLayoutType.WRAP_POLYGON,
  WRAP_SQUARE: PositionedObjectLayoutType.WRAP_SQUARE,
  WRAP_THROUGH: PositionedObjectLayoutType.WRAP_THROUGH,
  WRAP_TIGHT: PositionedObjectLayoutType.WRAP_TIGHT,
  WRAP_TOP_AND_BOTTOM: PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM,
} as const;
export type DocsChartLayoutType =
  (typeof DocsChartLayoutType)[keyof typeof DocsChartLayoutType];

export enum DocsColumnPositionEnum {
  LEFT = 'left',
  RIGHT = 'right',
}

export enum DocsListSelectionMode {
  Item = 'item',
  Level = 'level',
  List = 'list',
}

export enum DocShapeAnchorPosition {
  PARAGRAPH_START = 'paragraphStart',
  PARAGRAPH_END = 'paragraphEnd',
  OFFSET = 'offset',
}

export const DashStyleType = {
  ...CoreDashStyleType,
  DASHED: CoreDashStyleType.DASH,
} as const;
export type DashStyleType = CoreDashStyleType;

export enum DocsTableBorderPreset {
  All = 'all',
  Inner = 'inner',
  Outer = 'outer',
  Top = 'top',
  Bottom = 'bottom',
  Left = 'left',
  Right = 'right',
  None = 'none',
  InnerHorizontal = 'innerHorizontal',
  InnerVertical = 'innerVertical',
}

export enum DocsTableColumnInsertPosition {
  Left = 'left',
  Right = 'right',
}

export enum DocsTableColumnType {
  Text = 'text',
  Number = 'number',
  Date = 'date',
  Checkbox = 'checkbox',
  Dropdown = 'dropdown',
}

export enum DocsTableInsertTablePosition {
  Selection = 'selection',
  DocumentEnd = 'documentEnd',
  Offset = 'offset',
}

export enum DocsTableRowInsertPosition {
  Above = 'above',
  Below = 'below',
}

export enum DocsTableSelectionKind {
  None = 'none',
  Text = 'text',
  Cell = 'cell',
  Range = 'range',
  Row = 'row',
  Column = 'column',
  Table = 'table',
}

export enum DocsTableSortDirection {
  Asc = 'asc',
  Desc = 'desc',
}

export enum ChartTypeString {
  Line = 'line',
  Column = 'column',
  Bar = 'bar',
  Pie = 'pie',
  Area = 'area',
  Scatter = 'scatter',
  Radar = 'radar',
  Doughnut = 'doughnut',
  Funnel = 'funnel',
  Combo = 'combo',
}

export enum ShapeTypeEnum {
  Rect = 'rect',
  RoundRect = 'roundRect',
  Ellipse = 'ellipse',
  Diamond = 'diamond',
  Triangle = 'triangle',
  Parallelogram = 'parallelogram',
  RightArrow = 'rightArrow',
  LeftArrow = 'leftArrow',
  CalloutBubble = 'calloutBubble',
  Star5 = 'star5',
  Line = 'line',
  Connector = 'connector',
}

export enum ShapeFillEnum {
  NoFill = 'noFill',
  SolidFill = 'solidFill',
  GradientFill = 'gradientFill',
}

export enum ShapeLineTypeEnum {
  NoLine = 'noLine',
  SolidLine = 'solidLine',
  DashedLine = 'dashedLine',
}

export enum ExchangeDocType {
  TRADITIONAL = 'traditional',
  MODERN = 'modern',
}

export { ListGlyphType, PresetListType };

export interface IFDocsProEnumMixin {
  DocsChartInsertAnchorKind: typeof DocsChartInsertAnchorKind;
  DocsChartLayoutType: typeof DocsChartLayoutType;
  DocsColumnPositionEnum: typeof DocsColumnPositionEnum;
  DocsListSelectionMode: typeof DocsListSelectionMode;
  ListGlyphType: typeof ListGlyphType;
  PresetListType: typeof PresetListType;
  DocShapeAnchorPosition: typeof DocShapeAnchorPosition;
  DashStyleType: typeof DashStyleType;
  DocsTableBorderPreset: typeof DocsTableBorderPreset;
  DocsTableColumnInsertPosition: typeof DocsTableColumnInsertPosition;
  DocsTableColumnType: typeof DocsTableColumnType;
  DocsTableInsertTablePosition: typeof DocsTableInsertTablePosition;
  DocsTableRowInsertPosition: typeof DocsTableRowInsertPosition;
  DocsTableSelectionKind: typeof DocsTableSelectionKind;
  DocsTableSortDirection: typeof DocsTableSortDirection;
  ChartTypeString: typeof ChartTypeString;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ExchangeDocType: typeof ExchangeDocType;
}

export class FDocsProEnumMixin extends FEnum implements IFDocsProEnumMixin {
  override get DocsChartInsertAnchorKind(): typeof DocsChartInsertAnchorKind {
    return DocsChartInsertAnchorKind;
  }

  override get DocsChartLayoutType(): typeof DocsChartLayoutType {
    return DocsChartLayoutType;
  }

  override get DocsColumnPositionEnum(): typeof DocsColumnPositionEnum {
    return DocsColumnPositionEnum;
  }

  override get DocsListSelectionMode(): typeof DocsListSelectionMode {
    return DocsListSelectionMode;
  }

  override get ListGlyphType(): typeof ListGlyphType {
    return ListGlyphType;
  }

  override get PresetListType(): typeof PresetListType {
    return PresetListType;
  }

  override get DocShapeAnchorPosition(): typeof DocShapeAnchorPosition {
    return DocShapeAnchorPosition;
  }

  override get DashStyleType(): typeof DashStyleType {
    return DashStyleType;
  }

  override get DocsTableBorderPreset(): typeof DocsTableBorderPreset {
    return DocsTableBorderPreset;
  }

  override get DocsTableColumnInsertPosition(): typeof DocsTableColumnInsertPosition {
    return DocsTableColumnInsertPosition;
  }

  override get DocsTableColumnType(): typeof DocsTableColumnType {
    return DocsTableColumnType;
  }

  override get DocsTableInsertTablePosition(): typeof DocsTableInsertTablePosition {
    return DocsTableInsertTablePosition;
  }

  override get DocsTableRowInsertPosition(): typeof DocsTableRowInsertPosition {
    return DocsTableRowInsertPosition;
  }

  override get DocsTableSelectionKind(): typeof DocsTableSelectionKind {
    return DocsTableSelectionKind;
  }

  override get DocsTableSortDirection(): typeof DocsTableSortDirection {
    return DocsTableSortDirection;
  }

  override get ChartTypeString(): typeof ChartTypeString {
    return ChartTypeString;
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

  override get ExchangeDocType(): typeof ExchangeDocType {
    return ExchangeDocType;
  }
}

for (const name of Object.getOwnPropertyNames(FDocsProEnumMixin.prototype)) {
  if (name === 'constructor') continue;
  const existing = Object.getOwnPropertyDescriptor(FEnum.prototype, name);
  if (existing && existing.get && !existing.set && existing.configurable) {
    delete (FEnum.prototype as unknown as Record<string, unknown>)[name];
  }
}

FEnum.extend(FDocsProEnumMixin);

const enumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (enumSingleton) {
  for (const name of Object.getOwnPropertyNames(FDocsProEnumMixin.prototype)) {
    if (name !== 'constructor') {
      enumSingleton[name] = (FDocsProEnumMixin.prototype as unknown as Record<string, unknown>)[
        name
      ];
    }
  }
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFDocsProEnumMixin {}
}
