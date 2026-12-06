export const UNIVER_SLIDE_SCHEMA = 'univer.slide.v1' as const;
export const UNIVER_SLIDE_SCHEMA_VERSION = 1 as const;

export type SlideSizePreset = '16:9' | '4:3' | 'A4' | 'custom';

export interface ISlideSize {
  preset: SlideSizePreset;
  widthPt: number;
  heightPt: number;
}

export const SLIDE_SIZE_PRESETS: Record<Exclude<SlideSizePreset, 'custom'>, ISlideSize> = {
  '16:9': { preset: '16:9', widthPt: 960, heightPt: 540 },
  '4:3': { preset: '4:3', widthPt: 960, heightPt: 720 },
  A4: { preset: 'A4', widthPt: 841.89, heightPt: 595.28 },
};

export interface ISlideThemeColors {
  primary: string;
  secondary: string;
  accent1: string;
  accent2: string;
  accent3: string;
  accent4: string;
  accent5: string;
  accent6: string;
  background: string;
  text: string;
}

export interface ISlideTheme {
  name: string;
  colors: ISlideThemeColors;
  majorFont: string;
  minorFont: string;
}

export const SLIDE_THEME_PRESETS: ISlideTheme[] = [
  {
    name: '商务深蓝 (Executive Blue)',
    colors: {
      primary: '#1d4ed8',
      secondary: '#0f172a',
      accent1: '#2563eb',
      accent2: '#0ea5e9',
      accent3: '#10b981',
      accent4: '#f59e0b',
      accent5: '#8b5cf6',
      accent6: '#ec4899',
      background: '#ffffff',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '极简石墨 (Modern Slate)',
    colors: {
      primary: '#334155',
      secondary: '#0f172a',
      accent1: '#475569',
      accent2: '#2563eb',
      accent3: '#0d9488',
      accent4: '#ea580c',
      accent5: '#6366f1',
      accent6: '#e11d48',
      background: '#f8fafc',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '翡翠增长 (Emerald Growth)',
    colors: {
      primary: '#047857',
      secondary: '#064e3b',
      accent1: '#10b981',
      accent2: '#0284c7',
      accent3: '#f59e0b',
      accent4: '#6366f1',
      accent5: '#14b8a6',
      accent6: '#f43f5e',
      background: '#ffffff',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '琥珀暖金 (Warm Amber)',
    colors: {
      primary: '#b45309',
      secondary: '#451a03',
      accent1: '#d97706',
      accent2: '#2563eb',
      accent3: '#059669',
      accent4: '#dc2626',
      accent5: '#7c3aed',
      accent6: '#0891b2',
      background: '#fffbeb',
      text: '#1c1917',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '暗夜科技 (Dark Tech)',
    colors: {
      primary: '#38bdf8',
      secondary: '#e2e8f0',
      accent1: '#38bdf8',
      accent2: '#818cf8',
      accent3: '#34d399',
      accent4: '#fbbf24',
      accent5: '#f472b6',
      accent6: '#fb7185',
      background: '#0f172a',
      text: '#f8fafc',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
];

export type SlideLayoutType =
  | 'title'
  | 'titleAndContent'
  | 'sectionHeader'
  | 'twoColumn'
  | 'comparison'
  | 'blank';

export type SlidePlaceholderRole =
  | 'title'
  | 'subtitle'
  | 'body'
  | 'leftColumn'
  | 'rightColumn'
  | 'leftHeader'
  | 'rightHeader'
  | 'caption';

export interface ISlidePlaceholderSlot {
  id: string;
  role: SlidePlaceholderRole;
  x: number;
  y: number;
  width: number;
  height: number;
  defaultText?: string;
  fontSize?: number;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
}

export interface ISlideBackground {
  type: 'solid' | 'gradient' | 'image';
  color?: string;
  gradientFrom?: string;
  gradientTo?: string;
  gradientAngleDeg?: number;
  imageSrc?: string;
  imageOpacity?: number;
}

export interface ISlideMaster {
  id: string;
  name: string;
  background?: ISlideBackground;
  accentBar?: boolean;
  footerText?: string;
  masterElements?: ISlideElement[];
}

export interface ISlideLayout {
  id: string;
  masterId: string;
  type: SlideLayoutType;
  name: string;
  placeholders: ISlidePlaceholderSlot[];
  background?: ISlideBackground;
  layoutElements?: ISlideElement[];
}

export interface ISlideSection {
  id: string;
  title: string;
  slideIds: string[];
  collapsed?: boolean;
}

export type SlideTransitionType =
  | 'none'
  | 'fade'
  | 'push'
  | 'wipe'
  | 'split'
  | 'zoom'
  | 'morph';

export type SlideDirection = 'left' | 'right' | 'up' | 'down';

export interface ISlideTransition {
  type: SlideTransitionType;
  direction?: SlideDirection;
  durationMs?: number;
  advanceAfterMs?: number;
}

export type SlideAnimationCategory = 'entrance' | 'emphasis' | 'exit';

export type SlideAnimationEffect =
  | 'appear'
  | 'fadeIn'
  | 'flyIn'
  | 'zoomIn'
  | 'wipe'
  | 'pulse'
  | 'fadeOut';

export type SlideAnimationTrigger = 'onClick' | 'withPrevious' | 'afterPrevious';

export interface ISlideAnimation {
  id: string;
  elementId: string;
  category: SlideAnimationCategory;
  effect: SlideAnimationEffect;
  trigger: SlideAnimationTrigger;
  durationMs: number;
  delayMs: number;
  direction?: SlideDirection;
}

export type SlideElementType =
  | 'text'
  | 'shape'
  | 'connector'
  | 'image'
  | 'svg'
  | 'table'
  | 'chart'
  | 'smartArt'
  | 'codeBlock'
  | 'sheetEmbed'
  | 'video'
  | 'audio'
  | 'group';

export type SlideActionTrigger = 'click' | 'hover';

export type SlideActionType =
  | 'none'
  | 'nextSlide'
  | 'prevSlide'
  | 'firstSlide'
  | 'lastSlide'
  | 'slide'
  | 'endShow'
  | 'url';

export interface ISlideElementAction {
  trigger: SlideActionTrigger;
  type: SlideActionType;
  targetSlideId?: string;
  url?: string;
  tooltip?: string;
}

export interface ISlideElementBase {
  id: string;
  type: SlideElementType;
  name?: string;
  morphName?: string;
  action?: ISlideElementAction;
  altText?: string;
  isDecorative?: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number;
  opacity?: number;
  locked?: boolean;
  hidden?: boolean;
  placeholderRole?: SlidePlaceholderRole;
  datasetBinding?: string;
}

export interface ISlideTextRun {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  highlightColor?: string;
}

export interface ISlideParagraph {
  runs: ISlideTextRun[];
  bullet?: boolean | 'disc' | 'number' | 'square';
  level?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  spaceAfterPt?: number;
}

export interface ISlideWordArtStyle {
  enabled: boolean;
  gradientFrom: string;
  gradientTo: string;
  gradientAngleDeg?: number;
  strokeColor?: string;
  strokeWidth?: number;
  shadowColor?: string;
  shadowBlur?: number;
  shadowOffsetX?: number;
  shadowOffsetY?: number;
}

export type SlideTextWarpPreset =
  | 'none'
  | 'archUp'
  | 'archDown'
  | 'wave'
  | 'inflate'
  | 'slantUp';

export interface ISlideTextElement extends ISlideElementBase {
  type: 'text';
  text: string;
  paragraphs?: ISlideParagraph[];
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold' | number;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  bullet?: boolean | 'disc' | 'number' | 'square';
  lineHeight?: number;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  borderRadius?: number;
  paddingPt?: number;
  wordArt?: ISlideWordArtStyle;
  textWarp?: SlideTextWarpPreset;
}

export type SlideShapeKind =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'parallelogram'
  | 'pentagon'
  | 'hexagon'
  | 'octagon'
  | 'star5'
  | 'star'
  | 'rightArrow'
  | 'arrowRight'
  | 'leftArrow'
  | 'chevron'
  | 'callout'
  | 'cloud'
  | 'plus'
  | 'custom';

export type SlideShapeBooleanMode = 'union' | 'intersect' | 'subtract' | 'fragment';

export interface ISlideShapeElement extends ISlideElementBase {
  type: 'shape';
  shapeType: SlideShapeKind;
  fillColor: string;
  gradientFrom?: string;
  gradientTo?: string;
  strokeColor: string;
  strokeWidth: number;
  strokeDash?: 'solid' | 'dashed' | 'dotted';
  cornerRadius?: number;
  customPath?: string;
  /** Normalized `[0..1]` polygon contours (outer + optional hole rings) for proportional resizing of merged custom shapes */
  customPolygons?: Array<Array<{ x: number; y: number }>>;
  text?: string;
  textColor?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  textAlign?: 'left' | 'center' | 'right';
  textWarp?: SlideTextWarpPreset;
}

export type SlideConnectorKind = 'straight' | 'elbow' | 'curved';

export interface ISlideConnectorElement extends ISlideElementBase {
  type: 'connector';
  connectorType: SlideConnectorKind;
  fromElementId?: string;
  toElementId?: string;
  startX?: number;
  startY?: number;
  endX?: number;
  endY?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  strokeColor: string;
  strokeWidth: number;
  strokeDash?: 'solid' | 'dashed' | 'dotted';
  label?: string;
  labelColor?: string;
}

export interface ISlideImageCrop {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface ISlideImageElement extends ISlideElementBase {
  type: 'image' | 'svg';
  src: string;
  svgContent?: string;
  fit?: 'contain' | 'cover' | 'fill';
  crop?: ISlideImageCrop;
  borderRadius?: number;
  altText?: string;
}

export interface ISlideTableCell {
  text: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  bg?: string;
  fontSize?: number;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  rowSpan?: number;
  colSpan?: number;
  mergedInto?: { r: number; c: number };
}

export interface ISlideTableElement extends ISlideElementBase {
  type: 'table';
  rows: number;
  cols: number;
  colWidths: number[];
  rowHeights: number[];
  cells: ISlideTableCell[][];
  headerRow?: boolean;
  headerBg?: string;
  headerColor?: string;
  borderColor?: string;
  zebraBg?: string;
  datasetLoopCode?: string;
}

export type SlideChartType =
  | 'column'
  | 'columnStacked'
  | 'column3d'
  | 'bar'
  | 'barStacked'
  | 'bar3d'
  | 'line'
  | 'area'
  | 'pie'
  | 'pie3d'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'combo'
  | 'funnel'
  | 'waterfall'
  | 'treemap'
  | 'sunburst'
  | 'histogram'
  | 'boxplot'
  | 'sankey'
  | 'heatmap'
  | 'gauge'
  | 'candlestick';

export const SLIDE_CHART_TYPES: readonly SlideChartType[] = [
  'column',
  'columnStacked',
  'column3d',
  'bar',
  'barStacked',
  'bar3d',
  'line',
  'area',
  'pie',
  'pie3d',
  'doughnut',
  'scatter',
  'bubble',
  'radar',
  'combo',
  'funnel',
  'waterfall',
  'treemap',
  'sunburst',
  'histogram',
  'boxplot',
  'sankey',
  'heatmap',
  'gauge',
  'candlestick',
] as const;

export interface ISlideChartSeries {
  name: string;
  values: number[];
  color?: string;
  seriesType?: 'column' | 'line';
}

export interface ISlideChartValueFieldBinding {
  field: string;
  name?: string;
  color?: string;
  seriesType?: 'column' | 'line';
}

export interface ISlideChartElement extends ISlideElementBase {
  type: 'chart';
  chartType: SlideChartType;
  title?: string;
  categories: string[];
  series: ISlideChartSeries[];
  colors?: string[];
  showLegend?: boolean;
  showGrid?: boolean;
  showValues?: boolean;
  datasetCode?: string;
  categoryField?: string;
  valueFields?: ISlideChartValueFieldBinding[];
}

export type SlideSmartArtLayout = 'process' | 'cycle' | 'hierarchy' | 'list' | 'pyramid';

export interface ISlideSmartArtItem {
  id: string;
  title: string;
  subtitle?: string;
  color?: string;
  children?: ISlideSmartArtItem[];
}

export interface ISlideSmartArtElement extends ISlideElementBase {
  type: 'smartArt';
  layout: SlideSmartArtLayout;
  items: ISlideSmartArtItem[];
  title?: string;
  accentColor?: string;
}

export interface ISlideCodeBlockElement extends ISlideElementBase {
  type: 'codeBlock';
  language: string;
  code: string;
  codeTheme?: 'dark' | 'light';
  fontSize?: number;
  title?: string;
}

export interface ISlideSheetEmbedElement extends ISlideElementBase {
  type: 'sheetEmbed';
  title?: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  sourceUnitId?: string;
  accentColor?: string;
}

export interface ISlideMediaElement extends ISlideElementBase {
  type: 'video' | 'audio';
  src: string;
  poster?: string;
  autoPlay?: boolean;
  loop?: boolean;
  muted?: boolean;
  startTimeSec?: number;
  endTimeSec?: number;
}

export interface ISlideGroupElement extends ISlideElementBase {
  type: 'group';
  /** Child elements stored in group-local coordinates relative to `(0, 0) .. (childExtentWidth ?? width, childExtentHeight ?? height)` */
  children: ISlideElement[];
  /** Reference width of child local coordinate space (mirrors OOXML `<a:chExt cx>`) for proportional scaling */
  childExtentWidth?: number;
  /** Reference height of child local coordinate space (mirrors OOXML `<a:chExt cy>`) for proportional scaling */
  childExtentHeight?: number;
}

export type ISlideElement =
  | ISlideTextElement
  | ISlideShapeElement
  | ISlideConnectorElement
  | ISlideImageElement
  | ISlideTableElement
  | ISlideChartElement
  | ISlideSmartArtElement
  | ISlideCodeBlockElement
  | ISlideSheetEmbedElement
  | ISlideMediaElement
  | ISlideGroupElement;

export interface ISlideCommentReply {
  id: string;
  author: string;
  text: string;
  createdAt: string;
}

export interface ISlideCommentThread {
  id: string;
  x: number;
  y: number;
  elementId?: string;
  author: string;
  text: string;
  resolved?: boolean;
  createdAt: string;
  replies: ISlideCommentReply[];
}

export interface ISlideDeckPermissionConfig {
  readOnly?: boolean;
  protectedSlideIds?: string[];
  lockedElementIds?: string[];
  allowedEditors?: string[];
  currentActor?: string;
}

export type SlideFindMatchTarget = 'element' | 'tableCell' | 'smartArt' | 'notes';

export interface ISlideFindOptions {
  includeNotes?: boolean;
  includeSpeakerNotes?: boolean;
  matchCase?: boolean;
  wholeWord?: boolean;
  slideId?: string;
}

export interface ISlideFindMatch {
  slideId: string;
  slideIndex: number;
  target: SlideFindMatchTarget;
  elementId?: string;
  groupId?: string;
  row?: number;
  col?: number;
  snippet: string;
  count: number;
}

export type SlideAccessibilityIssueSeverity = 'error' | 'warning';

export type SlideAccessibilityIssueCode =
  | 'MISSING_ALT_TEXT'
  | 'MISSING_SLIDE_TITLE'
  | 'DUPLICATE_SLIDE_TITLE'
  | 'SMALL_FONT_SIZE';

export interface ISlideAccessibilityIssue {
  code: SlideAccessibilityIssueCode;
  severity: SlideAccessibilityIssueSeverity;
  slideId: string;
  slideIndex: number;
  elementId?: string;
  message: string;
}

export interface ISlideAccessibilityInspectionResult {
  passed: boolean;
  score: number;
  issues: ISlideAccessibilityIssue[];
  readingOrderBySlide: Record<string, string[]>;
}

export interface ISlideShowSettings {
  autoAdvanceDefaultMs?: number;
  loopContinuously?: boolean;
  showMediaControls?: boolean;
}

export interface ISlidePage {
  id: string;
  title: string;
  layoutId: string;
  hidden?: boolean;
  showSlideNumber?: boolean;
  speakerNotes?: string;
  background?: ISlideBackground;
  transition?: ISlideTransition;
  animations: ISlideAnimation[];
  elementOrder: string[];
  readingOrder?: string[];
  elements: Record<string, ISlideElement>;
  comments?: ISlideCommentThread[];
}

export interface ISlideUnitData {
  schema?: string;
  schemaVersion?: number;
  id: string;
  name: string;
  rev: number;
  activeSlideId: string;
  slideSize: ISlideSize;
  theme: ISlideTheme;
  masters: ISlideMaster[];
  layouts: ISlideLayout[];
  sections: ISlideSection[];
  slideOrder: string[];
  slides: Record<string, ISlidePage>;
  slideshowSettings?: ISlideShowSettings;
  permissions?: ISlideDeckPermissionConfig;
  metadata?: Record<string, unknown>;
}
