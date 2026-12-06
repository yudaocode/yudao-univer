import { generateRandomId, Tools, UnitModel, UniverInstanceType } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  type ISlideData,
  type ISlideElement,
  type ISlideLayout,
  type ISlideLayoutPage,
  type ISlideMaster,
  type ISlideMasterPage,
  type ISlidePage,
  type ISlideParagraph,
  type ISlideSection,
  type ISlideShowSettings,
  type ISlideSize,
  type ISlideTextElement,
  type ISlideTheme,
  type ISlideUnitData,
  mapInternalSizeToPageSize,
  mapSlidePageSizeToInternal,
  normalizeBackgroundInput,
  normalizeProSlideElement,
  normalizeProSlidePage,
  PageTypeEnum,
  parseSlidePluginResources,
  SLIDE_SIZE_PRESETS,
  SLIDE_THEME_PRESETS,
  type SlideLayoutType,
  SlidePageLayoutTypeEnum,
  UNIVER_SLIDE_SCHEMA,
  UNIVER_SLIDE_SCHEMA_VERSION,
} from '../types/slide-data';

export function createDefaultSlideMasters(theme: ISlideTheme = SLIDE_THEME_PRESETS[0]): ISlideMaster[] {
  return [
    {
      id: 'master-default',
      name: '标准商务母版',
      background: { type: 'solid', color: theme.colors.background },
      accentBar: true,
      footerText: 'Univer Slides Presentation',
    },
  ];
}

export function createDefaultSlideLayouts(masterId = 'master-default'): ISlideLayout[] {
  return [
    {
      id: 'layout-title',
      masterId,
      type: 'title',
      name: '标题幻灯片',
      placeholders: [
        {
          id: 'ph-title-main',
          role: 'title',
          x: 90,
          y: 185,
          width: 780,
          height: 84,
          defaultText: '单击此处添加主标题',
          fontSize: 40,
          bold: true,
          align: 'center',
        },
        {
          id: 'ph-title-sub',
          role: 'subtitle',
          x: 150,
          y: 285,
          width: 660,
          height: 54,
          defaultText: '单击此处添加副标题与汇报人信息',
          fontSize: 20,
          bold: false,
          align: 'center',
        },
      ],
    },
    {
      id: 'layout-title-content',
      masterId,
      type: 'titleAndContent',
      name: '标题和内容',
      placeholders: [
        {
          id: 'ph-tc-title',
          role: 'title',
          x: 56,
          y: 36,
          width: 848,
          height: 56,
          defaultText: '单击此处添加页面标题',
          fontSize: 28,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-tc-body',
          role: 'body',
          x: 56,
          y: 112,
          width: 848,
          height: 376,
          defaultText: '双击编辑核心论点与业务数据说明\n支持项目符号、图表与动态数据集绑定',
          fontSize: 18,
          bold: false,
          align: 'left',
        },
      ],
    },
    {
      id: 'layout-section-header',
      masterId,
      type: 'sectionHeader',
      name: '节标题',
      placeholders: [
        {
          id: 'ph-sec-title',
          role: 'title',
          x: 72,
          y: 200,
          width: 816,
          height: 74,
          defaultText: '章节标题',
          fontSize: 36,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-sec-sub',
          role: 'subtitle',
          x: 72,
          y: 286,
          width: 640,
          height: 48,
          defaultText: '章节导读与关键议题概览',
          fontSize: 18,
          bold: false,
          align: 'left',
        },
      ],
    },
    {
      id: 'layout-two-column',
      masterId,
      type: 'twoColumn',
      name: '两栏内容',
      placeholders: [
        {
          id: 'ph-2c-title',
          role: 'title',
          x: 56,
          y: 36,
          width: 848,
          height: 56,
          defaultText: '双栏结构页面标题',
          fontSize: 28,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-2c-left',
          role: 'leftColumn',
          x: 56,
          y: 112,
          width: 410,
          height: 376,
          defaultText: '左侧要点栏\n关键指标与策略分析',
          fontSize: 17,
          bold: false,
          align: 'left',
        },
        {
          id: 'ph-2c-right',
          role: 'rightColumn',
          x: 494,
          y: 112,
          width: 410,
          height: 376,
          defaultText: '右侧内容栏\n执行路径与交付里程碑',
          fontSize: 17,
          bold: false,
          align: 'left',
        },
      ],
    },
    {
      id: 'layout-comparison',
      masterId,
      type: 'comparison',
      name: '对比版式',
      placeholders: [
        {
          id: 'ph-cmp-title',
          role: 'title',
          x: 56,
          y: 36,
          width: 848,
          height: 54,
          defaultText: '方案对比分析',
          fontSize: 28,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-cmp-lh',
          role: 'leftHeader',
          x: 56,
          y: 108,
          width: 410,
          height: 40,
          defaultText: '方案 A：稳健推进',
          fontSize: 18,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-cmp-left',
          role: 'leftColumn',
          x: 56,
          y: 156,
          width: 410,
          height: 332,
          defaultText: '低投入风险可控\n周期可预期',
          fontSize: 16,
          bold: false,
          align: 'left',
        },
        {
          id: 'ph-cmp-rh',
          role: 'rightHeader',
          x: 494,
          y: 108,
          width: 410,
          height: 40,
          defaultText: '方案 B：敏捷加速',
          fontSize: 18,
          bold: true,
          align: 'left',
        },
        {
          id: 'ph-cmp-right',
          role: 'rightColumn',
          x: 494,
          y: 156,
          width: 410,
          height: 332,
          defaultText: '快速抢占增量市场\n规模化协同效应显著',
          fontSize: 16,
          bold: false,
          align: 'left',
        },
      ],
    },
    {
      id: 'layout-blank',
      masterId,
      type: 'blank',
      name: '空白版式',
      placeholders: [],
    },
  ];
}

export function syncTextAndParagraphs(el: ISlideTextElement): ISlideTextElement {
  const clone = Tools.deepClone(el);
  if (clone.paragraphs && clone.paragraphs.length > 0 && !clone.text) {
    clone.text = clone.paragraphs
      .map((p) => p.runs.map((r) => r.text).join(''))
      .join('\n');
  } else if (clone.text !== undefined) {
    const lines = clone.text.split('\n');
    if (!clone.paragraphs || clone.paragraphs.length !== lines.length) {
      clone.paragraphs = lines.map(
        (line): ISlideParagraph => ({
          runs: [
            {
              text: line,
              fontFamily: clone.fontFamily,
              fontSize: clone.fontSize,
              bold: clone.fontWeight === 'bold' || (typeof clone.fontWeight === 'number' && clone.fontWeight >= 600),
              italic: clone.italic,
              underline: clone.underline,
              color: clone.color,
            },
          ],
          bullet: clone.bullet,
          align: clone.align,
          lineHeight: clone.lineHeight,
        })
      );
    }
  }
  return clone;
}

export function createElementsFromLayout(
  layout: ISlideLayout,
  theme: ISlideTheme,
  slideSize: ISlideSize = SLIDE_SIZE_PRESETS['16:9']
): { elements: Record<string, ISlideElement>; elementOrder: string[] } {
  const scaleX = slideSize.widthPt / 960;
  const scaleY = slideSize.heightPt / 540;
  const elements: Record<string, ISlideElement> = {};
  const elementOrder: string[] = [];

  for (const slot of layout.placeholders) {
    const elId = `el-${generateRandomId(6)}`;
    const isTitle = slot.role === 'title';
    const isHeader = slot.role === 'leftHeader' || slot.role === 'rightHeader';
    const textEl: ISlideTextElement = syncTextAndParagraphs({
      id: elId,
      type: 'text',
      name: isTitle ? '标题文本' : '正文占位符',
      placeholderRole: slot.role,
      x: Math.round(slot.x * scaleX),
      y: Math.round(slot.y * scaleY),
      width: Math.round(slot.width * scaleX),
      height: Math.round(slot.height * scaleY),
      text: slot.defaultText ?? '',
      fontFamily: isTitle ? theme.majorFont : theme.minorFont,
      fontSize: slot.fontSize ?? (isTitle ? 32 : 18),
      fontWeight: slot.bold || isTitle || isHeader ? 'bold' : 'normal',
      color: isHeader ? theme.colors.primary : slot.role === 'subtitle' ? '#475569' : theme.colors.text,
      align: slot.align ?? 'left',
      verticalAlign: isTitle ? 'middle' : 'top',
      bullet: slot.role === 'body' || slot.role === 'leftColumn' || slot.role === 'rightColumn' ? 'disc' : false,
      lineHeight: 1.4,
    });
    elements[elId] = textEl;
    elementOrder.push(elId);
  }

  return { elements, elementOrder };
}

export function findLayoutByTypeOrId(
  layouts: ISlideLayout[],
  layoutIdOrType?: string | SlideLayoutType
): ISlideLayout {
  if (layoutIdOrType) {
    const exact = layouts.find((l) => l.id === layoutIdOrType || l.type === layoutIdOrType);
    if (exact) return exact;
  }
  return layouts.find((l) => l.type === 'titleAndContent') ?? layouts[0] ?? createDefaultSlideLayouts()[1];
}

export function createDefaultSlideUnitData(
  partial?: Partial<ISlideUnitData> | Partial<ISlideData>
): ISlideUnitData {
  const raw = (partial ?? {}) as Partial<ISlideUnitData> & Partial<ISlideData>;
  const id = raw.id || `slide-deck-${generateRandomId(6)}`;
  const slideSize: ISlideSize = raw.slideSize
    ? { ...raw.slideSize }
    : raw.defaultPageSize
      ? mapSlidePageSizeToInternal(raw.defaultPageSize)
      : { ...SLIDE_SIZE_PRESETS['16:9'] };
  const defaultPageSize = raw.defaultPageSize
    ? { ...mapInternalSizeToPageSize(slideSize), ...raw.defaultPageSize }
    : mapInternalSizeToPageSize(slideSize);

  const rawTheme = raw.theme as (ISlideTheme & { colorScheme?: Record<string, string>; fontScheme?: { heading?: string; body?: string } }) | undefined;
  const theme: ISlideTheme =
    rawTheme && 'colors' in rawTheme && rawTheme.colors
      ? Tools.deepClone(rawTheme)
      : rawTheme && (rawTheme.colorScheme || rawTheme.fontScheme)
        ? {
            name: rawTheme.name || SLIDE_THEME_PRESETS[0].name,
            colors: {
              ...SLIDE_THEME_PRESETS[0].colors,
              ...(rawTheme.colorScheme?.accent1 ? { primary: rawTheme.colorScheme.accent1, accent1: rawTheme.colorScheme.accent1 } : {}),
              ...(rawTheme.colorScheme?.dk1 ? { text: rawTheme.colorScheme.dk1 } : {}),
              ...(rawTheme.colorScheme?.lt1 ? { background: rawTheme.colorScheme.lt1 } : {}),
            },
            majorFont: rawTheme.fontScheme?.heading || SLIDE_THEME_PRESETS[0].majorFont,
            minorFont: rawTheme.fontScheme?.body || SLIDE_THEME_PRESETS[0].minorFont,
          }
        : Tools.deepClone(SLIDE_THEME_PRESETS[0]);

  const parsedResources = parseSlidePluginResources(raw.resources);

  let masters: ISlideMaster[];
  if (raw.masters && raw.masters.length > 0) {
    masters = Tools.deepClone(raw.masters);
  } else if (raw.masterPages && Object.keys(raw.masterPages).length > 0) {
    const order = raw.masterPageOrder ?? Object.keys(raw.masterPages);
    masters = order
      .map((mid) => raw.masterPages?.[mid])
      .filter((mp): mp is ISlideMasterPage => Boolean(mp))
      .map((mp) => ({
        id: mp.id,
        name: mp.name || 'Master',
        background: normalizeBackgroundInput(mp.background) ?? { type: 'solid', color: theme.colors.background },
        footerText: mp.headerFooter?.footer?.text,
        masterElements: (mp.elementOrder ?? Object.keys(mp.elements ?? {}))
          .map((eid) => mp.elements?.[eid])
          .filter((e): e is Record<string, unknown> => Boolean(e))
          .map((e) => normalizeProSlideElement(e, parsedResources)),
      }));
    if (masters.length === 0) masters = createDefaultSlideMasters(theme);
  } else {
    masters = createDefaultSlideMasters(theme);
  }

  let layouts: ISlideLayout[];
  if (raw.layouts && raw.layouts.length > 0) {
    layouts = Tools.deepClone(raw.layouts);
  } else if (raw.layoutPages && Object.keys(raw.layoutPages).length > 0) {
    const order = raw.layoutPageOrder ?? Object.keys(raw.layoutPages);
    const defaultLayouts = createDefaultSlideLayouts(masters[0].id);
    layouts = order
      .map((lid) => raw.layoutPages?.[lid])
      .filter((lp): lp is ISlideLayoutPage => Boolean(lp))
      .map((lp) => {
        const mappedType: SlideLayoutType =
          lp.layoutType === SlidePageLayoutTypeEnum.Title
            ? 'title'
            : lp.layoutType === SlidePageLayoutTypeEnum.Blank
              ? 'blank'
              : lp.layoutType === SlidePageLayoutTypeEnum.TwoColumns
                ? 'twoColumn'
                : lp.layoutType === SlidePageLayoutTypeEnum.Comparison
                  ? 'comparison'
                  : lp.layoutType === SlidePageLayoutTypeEnum.SectionHeader
                    ? 'sectionHeader'
                    : 'titleAndContent';
        const fallback = defaultLayouts.find((d) => d.type === mappedType) ?? defaultLayouts[1];
        return {
          id: lp.id,
          masterId: lp.masterPageId || masters[0].id,
          type: mappedType,
          name: lp.name || fallback.name,
          placeholders: Tools.deepClone(fallback.placeholders),
          ...(lp.background ? { background: normalizeBackgroundInput(lp.background) } : {}),
        };
      });
    if (layouts.length === 0) layouts = defaultLayouts;
  } else {
    layouts = createDefaultSlideLayouts(masters[0].id);
  }

  let slides: Record<string, ISlidePage>;
  let slideOrder: string[];

  const rawSlidesMap = raw.slides as Record<string, Record<string, unknown>> | undefined;
  if (rawSlidesMap && Object.keys(rawSlidesMap).length > 0) {
    const candidateOrder =
      raw.slideOrder && raw.slideOrder.length > 0 ? [...raw.slideOrder] : Object.keys(rawSlidesMap);
    slides = {};
    for (const [sid, sp] of Object.entries(rawSlidesMap)) {
      if (!sp) continue;
      slides[sid] = normalizeProSlidePage(
        { ...sp, id: sp.id ?? sid },
        layouts[0]?.id ?? 'layout-blank',
        parsedResources,
        {
          transitionRecords: raw.transitionRecords,
          slideTransitionRefs: raw.slideTransitionRefs,
        }
      );
    }
    slideOrder = candidateOrder.filter((sid) => Boolean(slides[sid]));
    if (slideOrder.length === 0) slideOrder = Object.keys(slides);
  } else {
    const firstSlideId = `slide-${generateRandomId(6)}`;
    const titleLayout = findLayoutByTypeOrId(layouts, 'title');
    const built = createElementsFromLayout(titleLayout, theme, slideSize);
    slides = {
      [firstSlideId]: {
        id: firstSlideId,
        pageType: PageTypeEnum.Slide,
        title: '封面：年度战略汇报',
        name: '封面：年度战略汇报',
        layoutId: titleLayout.id,
        showSlideNumber: false,
        speakerNotes: '欢迎各位参会，本页介绍本次汇报主题与核心议程。',
        background: { type: 'solid', color: theme.colors.background },
        transition: { type: 'fade', durationMs: 500 },
        animations: [],
        elementOrder: built.elementOrder,
        elements: built.elements,
      },
    };
    slideOrder = [firstSlideId];
  }

  const activeSlideId =
    raw.activeSlideId && slides[raw.activeSlideId] ? raw.activeSlideId : slideOrder[0];

  const sections: ISlideSection[] =
    raw.sections && raw.sections.length > 0
      ? Tools.deepClone(raw.sections)
      : [
          {
            id: 'section-default',
            title: '默认章节',
            slideIds: [...slideOrder],
            collapsed: false,
          },
        ];

  const masterPageOrder = raw.masterPageOrder ? [...raw.masterPageOrder] : masters.map((m) => m.id);
  const masterPages: Record<string, ISlideMasterPage> = raw.masterPages
    ? Tools.deepClone(raw.masterPages)
    : Object.fromEntries(
        masters.map((m) => [
          m.id,
          {
            id: m.id,
            pageType: PageTypeEnum.Master,
            name: m.name,
            background: m.background,
            elementOrder: (m.masterElements ?? []).map((e) => e.id),
            elements: Object.fromEntries(
              (m.masterElements ?? []).map((e) => [e.id, Tools.deepClone(e) as unknown as Record<string, unknown>])
            ),
          },
        ])
      );

  const layoutPageOrder = raw.layoutPageOrder ? [...raw.layoutPageOrder] : layouts.map((l) => l.id);
  const layoutPages: Record<string, ISlideLayoutPage> = raw.layoutPages
    ? Tools.deepClone(raw.layoutPages)
    : Object.fromEntries(
        layouts.map((l) => [
          l.id,
          {
            id: l.id,
            pageType: PageTypeEnum.Layout,
            layoutType:
              l.type === 'title'
                ? SlidePageLayoutTypeEnum.Title
                : l.type === 'blank'
                  ? SlidePageLayoutTypeEnum.Blank
                  : l.type === 'twoColumn'
                    ? SlidePageLayoutTypeEnum.TwoColumns
                    : l.type === 'comparison'
                      ? SlidePageLayoutTypeEnum.Comparison
                      : l.type === 'sectionHeader'
                        ? SlidePageLayoutTypeEnum.SectionHeader
                        : SlidePageLayoutTypeEnum.TitleAndBody,
            masterPageId: l.masterId,
            name: l.name,
            ...(l.background ? { background: l.background } : {}),
            elementOrder: (l.layoutElements ?? []).map((e) => e.id),
            elements: Object.fromEntries(
              (l.layoutElements ?? []).map((e) => [e.id, Tools.deepClone(e) as unknown as Record<string, unknown>])
            ),
          },
        ])
      );

  return {
    schema: UNIVER_SLIDE_SCHEMA,
    schemaVersion: raw.schemaVersion ?? UNIVER_SLIDE_SCHEMA_VERSION,
    id,
    name: raw.name ?? '未命名演示文稿',
    rev: raw.rev ?? 1,
    ...(raw.appVersion !== undefined ? { appVersion: raw.appVersion } : {}),
    ...(raw.locale !== undefined ? { locale: raw.locale } : {}),
    ...(raw.zoomRatio !== undefined ? { zoomRatio: raw.zoomRatio } : {}),
    activeSlideId,
    slideSize,
    defaultPageSize,
    theme,
    ...(raw.themes ? { themes: Tools.deepClone(raw.themes) } : {}),
    masters,
    masterPageOrder,
    masterPages,
    layouts,
    layoutPageOrder,
    layoutPages,
    ...(raw.handoutMasterPageOrder ? { handoutMasterPageOrder: [...raw.handoutMasterPageOrder] } : {}),
    ...(raw.handoutMasterPages ? { handoutMasterPages: Tools.deepClone(raw.handoutMasterPages) } : {}),
    ...(raw.notesMasterPageOrder ? { notesMasterPageOrder: [...raw.notesMasterPageOrder] } : {}),
    ...(raw.notesMasterPages ? { notesMasterPages: Tools.deepClone(raw.notesMasterPages) } : {}),
    ...(raw.transitionRecords ? { transitionRecords: Tools.deepClone(raw.transitionRecords) } : {}),
    ...(raw.slideTransitionRefs ? { slideTransitionRefs: Tools.deepClone(raw.slideTransitionRefs) } : {}),
    ...(raw.resources ? { resources: Tools.deepClone(raw.resources) } : {}),
    sections,
    slideOrder,
    slides,
    ...(raw.slideshowSettings ? { slideshowSettings: Tools.deepClone(raw.slideshowSettings) } : {}),
    ...(raw.permissions ? { permissions: Tools.deepClone(raw.permissions) } : {}),
    ...(raw.metadata ? { metadata: Tools.deepClone(raw.metadata) } : {}),
    ...(raw.custom !== undefined ? { custom: Tools.deepClone(raw.custom) } : {}),
  };
}

/**
 * Rich Executive & Automated Report Sample Deck showcasing WordArt, KPI cards, connectors,
 * native charts, SmartArt diagrams, `${}` / `#{}` dataset template tables, transitions, animations, and speaker notes.
 */
export function createSampleExecutiveDeckData(options?: { id?: string; name?: string }): ISlideUnitData {
  const theme = Tools.deepClone(SLIDE_THEME_PRESETS[0]);
  const slideSize = { ...SLIDE_SIZE_PRESETS['16:9'] };
  const masters = createDefaultSlideMasters(theme);
  const layouts = createDefaultSlideLayouts(masters[0].id);

  // Slide 1: Cover Slide with WordArt + Gradient Background
  const s1Id = 'slide-cover';
  const s1: ISlidePage = {
    id: s1Id,
    title: '经营分析封面',
    layoutId: 'layout-title',
    showSlideNumber: false,
    speakerNotes: '开场致谢并点明本季度核心增长亮点：营收与利润率双超预期。',
    background: {
      type: 'gradient',
      gradientFrom: '#0f172a',
      gradientTo: '#1e3a8a',
      gradientAngleDeg: 135,
    },
    transition: { type: 'fade', durationMs: 600 },
    animations: [
      {
        id: 'anim-cover-1',
        elementId: 'el-cover-title',
        category: 'entrance',
        effect: 'zoomIn',
        trigger: 'onClick',
        durationMs: 600,
        delayMs: 0,
      },
      {
        id: 'anim-cover-2',
        elementId: 'el-cover-sub',
        category: 'entrance',
        effect: 'fadeIn',
        trigger: 'afterPrevious',
        durationMs: 450,
        delayMs: 120,
      },
    ],
    elementOrder: ['el-cover-badge', 'el-cover-title', 'el-cover-sub'],
    elements: {
      'el-cover-badge': {
        id: 'el-cover-badge',
        type: 'shape',
        name: '季度徽章',
        shapeType: 'roundRect',
        x: 380,
        y: 128,
        width: 200,
        height: 36,
        fillColor: '#1d4ed8',
        strokeColor: '#60a5fa',
        strokeWidth: 1.5,
        cornerRadius: 18,
        text: '${meta.quarter} 经营复盘报告',
        textColor: '#e0f2fe',
        fontSize: 13,
        fontWeight: 'bold',
      },
      'el-cover-title': syncTextAndParagraphs({
        id: 'el-cover-title',
        type: 'text',
        name: '艺术字主标题',
        placeholderRole: 'title',
        x: 80,
        y: 184,
        width: 800,
        height: 92,
        text: '数字化经营分析与增长战略',
        fontSize: 44,
        fontWeight: 'bold',
        color: '#ffffff',
        align: 'center',
        verticalAlign: 'middle',
        wordArt: {
          enabled: true,
          gradientFrom: '#60a5fa',
          gradientTo: '#34d399',
          gradientAngleDeg: 0,
          shadowColor: 'rgba(15,23,42,0.55)',
          shadowBlur: 8,
          shadowOffsetX: 0,
          shadowOffsetY: 4,
        },
      }),
      'el-cover-sub': syncTextAndParagraphs({
        id: 'el-cover-sub',
        type: 'text',
        name: '封面副标题',
        placeholderRole: 'subtitle',
        x: 150,
        y: 294,
        width: 660,
        height: 64,
        text: '数据驱动决策 · 自动化报告生成引擎\n汇报部门：战略与经营分析中心',
        fontSize: 18,
        color: '#cbd5e1',
        align: 'center',
        lineHeight: 1.5,
      }),
    },
  };

  // Slide 2: KPI Cards + Chart + Connector
  const s2Id = 'slide-kpi-chart';
  const s2: ISlidePage = {
    id: s2Id,
    title: '核心指标与趋势图表',
    layoutId: 'layout-title-content',
    showSlideNumber: true,
    speakerNotes: '重点解读华东与华南大区营收增长曲线，关注 Q4 冲刺目标达成率。',
    background: { type: 'solid', color: '#ffffff' },
    transition: { type: 'push', direction: 'left', durationMs: 500 },
    animations: [
      {
        id: 'anim-s2-chart',
        elementId: 'el-s2-chart',
        category: 'entrance',
        effect: 'flyIn',
        direction: 'up',
        trigger: 'onClick',
        durationMs: 550,
        delayMs: 0,
      },
    ],
    elementOrder: ['el-s2-title', 'el-s2-kpi1', 'el-s2-kpi2', 'el-s2-conn', 'el-s2-chart'],
    elements: {
      'el-s2-title': syncTextAndParagraphs({
        id: 'el-s2-title',
        type: 'text',
        placeholderRole: 'title',
        x: 48,
        y: 28,
        width: 864,
        height: 48,
        text: '季度核心 KPI 与营收利润趋势 (${meta.quarter})',
        fontSize: 26,
        fontWeight: 'bold',
        color: '#0f172a',
      }),
      'el-s2-kpi1': {
        id: 'el-s2-kpi1',
        type: 'shape',
        name: '总营收卡片',
        shapeType: 'roundRect',
        x: 48,
        y: 96,
        width: 260,
        height: 112,
        fillColor: '#eff6ff',
        strokeColor: '#3b82f6',
        strokeWidth: 1.5,
        cornerRadius: 12,
        text: '季度总营收\n¥ ${kpi.revenue}',
        textColor: '#1e3a8a',
        fontSize: 20,
        fontWeight: 'bold',
      },
      'el-s2-kpi2': {
        id: 'el-s2-kpi2',
        type: 'shape',
        name: '净利润卡片',
        shapeType: 'roundRect',
        x: 48,
        y: 252,
        width: 260,
        height: 112,
        fillColor: '#ecfdf5',
        strokeColor: '#10b981',
        strokeWidth: 1.5,
        cornerRadius: 12,
        text: '净利率提升\n${kpi.margin}',
        textColor: '#065f46',
        fontSize: 20,
        fontWeight: 'bold',
      },
      'el-s2-conn': {
        id: 'el-s2-conn',
        type: 'connector',
        name: '指标关联线',
        connectorType: 'elbow',
        fromElementId: 'el-s2-kpi1',
        toElementId: 'el-s2-kpi2',
        x: 178,
        y: 208,
        width: 1,
        height: 44,
        endArrow: true,
        strokeColor: '#2563eb',
        strokeWidth: 2,
        label: '规模驱动盈利',
      },
      'el-s2-chart': {
        id: 'el-s2-chart',
        type: 'chart',
        name: '季度营收趋势图',
        x: 344,
        y: 96,
        width: 568,
        height: 392,
        chartType: 'combo',
        title: '分季度营业收入与毛利额对比 (百万元)',
        categories: ['Q1', 'Q2', 'Q3', 'Q4'],
        series: [
          { name: '营业收入', values: [128, 156, 189, 234], color: '#2563eb', seriesType: 'column' },
          { name: '毛利额', values: [52, 68, 86, 112], color: '#10b981', seriesType: 'line' },
        ],
        showLegend: true,
        showGrid: true,
        showValues: true,
        datasetCode: 'quarterlyTrend',
        categoryField: 'quarter',
        valueFields: [
          { field: 'revenue', name: '营业收入', color: '#2563eb', seriesType: 'column' },
          { field: 'profit', name: '毛利额', color: '#10b981', seriesType: 'line' },
        ],
      },
    },
  };

  // Slide 3: SmartArt Strategic Roadmap
  const s3Id = 'slide-smartart';
  const s3: ISlidePage = {
    id: s3Id,
    title: '战略推进路线图',
    layoutId: 'layout-title-content',
    showSlideNumber: true,
    speakerNotes: '展示四阶段闭环落地路径，可在右侧属性面板随时切换为循环图、组织架构图或金字塔。',
    background: { type: 'solid', color: '#ffffff' },
    transition: { type: 'wipe', direction: 'right', durationMs: 450 },
    animations: [],
    elementOrder: ['el-s3-title', 'el-s3-smartart', 'el-s3-note'],
    elements: {
      'el-s3-title': syncTextAndParagraphs({
        id: 'el-s3-title',
        type: 'text',
        placeholderRole: 'title',
        x: 48,
        y: 28,
        width: 864,
        height: 48,
        text: '全域增长闭环与产品演进路线图',
        fontSize: 26,
        fontWeight: 'bold',
        color: '#0f172a',
      }),
      'el-s3-smartart': {
        id: 'el-s3-smartart',
        type: 'smartArt',
        name: '战略流程图',
        x: 48,
        y: 104,
        width: 864,
        height: 240,
        layout: 'process',
        title: '四步高增长执行引擎',
        items: [
          { id: 'step-1', title: '数据底座汇聚', subtitle: '多源指标实时入湖', color: '#2563eb' },
          { id: 'step-2', title: '模板自动编排', subtitle: '动态图表与分页表格', color: '#0ea5e9' },
          { id: 'step-3', title: '多端协同评审', subtitle: '在线批注与激光笔演示', color: '#10b981' },
          { id: 'step-4', title: '一键分发归档', subtitle: '原生 PPTX 与矢量 PDF', color: '#8b5cf6' },
        ],
      },
      'el-s3-note': syncTextAndParagraphs({
        id: 'el-s3-note',
        type: 'text',
        name: '补充说明栏',
        x: 48,
        y: 372,
        width: 864,
        height: 112,
        text: '关键治理举措：\n统一经营分析口径，消除手工复制粘贴误差\n每周经营例会报告生成耗时从 6 小时缩短至 15 秒',
        fontSize: 16,
        color: '#334155',
        bullet: 'disc',
        fillColor: '#f8fafc',
        strokeColor: '#e2e8f0',
        strokeWidth: 1,
        borderRadius: 8,
        paddingPt: 12,
      }),
    },
  };

  // Slide 4: Dynamic Dataset Table (`#{}` loop ready)
  const s4Id = 'slide-table';
  const s4: ISlidePage = {
    id: s4Id,
    title: '区域销售明细表',
    layoutId: 'layout-title-content',
    showSlideNumber: true,
    speakerNotes: '本页表格支持 #{sales.region} 数据集循环自动扩行，超出单页行数上限时自动克隆续页。',
    background: { type: 'solid', color: '#ffffff' },
    transition: { type: 'split', durationMs: 450 },
    animations: [],
    elementOrder: ['el-s4-title', 'el-s4-table'],
    elements: {
      'el-s4-title': syncTextAndParagraphs({
        id: 'el-s4-title',
        type: 'text',
        placeholderRole: 'title',
        x: 48,
        y: 28,
        width: 864,
        height: 48,
        text: '各区域经营业绩达成明细表',
        fontSize: 26,
        fontWeight: 'bold',
        color: '#0f172a',
      }),
      'el-s4-table': {
        id: 'el-s4-table',
        type: 'table',
        name: '区域业绩表',
        x: 48,
        y: 98,
        width: 864,
        height: 220,
        rows: 4,
        cols: 4,
        colWidths: [220, 220, 220, 204],
        rowHeights: [44, 56, 56, 56],
        headerRow: true,
        headerBg: '#1d4ed8',
        headerColor: '#ffffff',
        borderColor: '#cbd5e1',
        zebraBg: '#f8fafc',
        datasetLoopCode: 'sales',
        cells: [
          [
            { text: '大区名称', bold: true, align: 'left' },
            { text: '负责人', bold: true, align: 'center' },
            { text: '季度营收 (万)', bold: true, align: 'right' },
            { text: '同比增长', bold: true, align: 'right' },
          ],
          [
            { text: '华东大区', align: 'left' },
            { text: '林远航', align: 'center' },
            { text: '9,860', align: 'right' },
            { text: '+28.4%', align: 'right', color: '#059669', bold: true },
          ],
          [
            { text: '华南大区', align: 'left' },
            { text: '陈思源', align: 'center' },
            { text: '7,420', align: 'right' },
            { text: '+21.9%', align: 'right', color: '#059669', bold: true },
          ],
          [
            { text: '华北大区', align: 'left' },
            { text: '周明哲', align: 'center' },
            { text: '6,150', align: 'right' },
            { text: '+17.2%', align: 'right', color: '#059669', bold: true },
          ],
        ],
      },
    },
  };

  return {
    schema: UNIVER_SLIDE_SCHEMA,
    schemaVersion: UNIVER_SLIDE_SCHEMA_VERSION,
    id: options?.id || `slide-exec-${generateRandomId(6)}`,
    name: options?.name || '季度经营分析与增长战略报告',
    rev: 1,
    activeSlideId: s1Id,
    slideSize,
    theme,
    masters,
    layouts,
    sections: [
      { id: 'sec-overview', title: '一、经营总览', slideIds: [s1Id, s2Id], collapsed: false },
      { id: 'sec-strategy', title: '二、战略与区域明细', slideIds: [s3Id, s4Id], collapsed: false },
    ],
    slideOrder: [s1Id, s2Id, s3Id, s4Id],
    slides: {
      [s1Id]: s1,
      [s2Id]: s2,
      [s3Id]: s3,
      [s4Id]: s4,
    },
  };
}

export class SlideUnitModel extends UnitModel<ISlideUnitData, UniverInstanceType.UNIVER_SLIDE> {
  override readonly type = UniverInstanceType.UNIVER_SLIDE;

  private _snapshot: ISlideUnitData;
  private readonly _name$: BehaviorSubject<string>;
  override readonly name$: Observable<string>;

  private readonly _activeSlideId$: BehaviorSubject<string>;
  readonly activeSlideId$: Observable<string>;

  private readonly _snapshotChanged$ = new Subject<ISlideUnitData>();
  readonly snapshotChanged$: Observable<ISlideUnitData> = this._snapshotChanged$.asObservable();

  constructor(snapshot?: Partial<ISlideUnitData> | Partial<ISlideData>) {
    super();
    this._snapshot = createDefaultSlideUnitData(snapshot);
    this._name$ = new BehaviorSubject<string>(this._snapshot.name);
    this.name$ = this._name$.asObservable();
    this._activeSlideId$ = new BehaviorSubject<string>(this._snapshot.activeSlideId);
    this.activeSlideId$ = this._activeSlideId$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._name$.complete();
    this._activeSlideId$.complete();
    this._snapshotChanged$.complete();
  }

  override getUnitId(): string {
    return this._snapshot.id;
  }

  override setName(name: string): void {
    this._snapshot.name = name;
    this._name$.next(name);
    this._notifyChange();
  }

  getName(): string {
    return this._snapshot.name;
  }

  override getSnapshot(): ISlideUnitData {
    return this._snapshot;
  }

  save(): ISlideUnitData {
    return Tools.deepClone(this._snapshot);
  }

  override getRev(): number {
    return this._snapshot.rev;
  }

  override incrementRev(): void {
    this._snapshot.rev += 1;
  }

  override setRev(rev: number): void {
    this._snapshot.rev = rev;
  }

  getSlideSize(): ISlideSize {
    return this._snapshot.slideSize;
  }

  getTheme(): ISlideTheme {
    return this._snapshot.theme;
  }

  getMasters(): ISlideMaster[] {
    return this._snapshot.masters;
  }

  getLayouts(): ISlideLayout[] {
    return this._snapshot.layouts;
  }

  getSections(): ISlideSection[] {
    return this._snapshot.sections;
  }

  getSlideShowSettings(): ISlideShowSettings | undefined {
    return this._snapshot.slideshowSettings;
  }

  getSlideOrder(): string[] {
    return this._snapshot.slideOrder;
  }

  getSlidesOrdered(): ISlidePage[] {
    return this._snapshot.slideOrder
      .map((id) => this._snapshot.slides[id])
      .filter((s): s is ISlidePage => Boolean(s));
  }

  getSlide(slideId: string): ISlidePage | undefined {
    return this._snapshot.slides[slideId];
  }

  getActiveSlideId(): string {
    return this._snapshot.activeSlideId;
  }

  getActiveSlide(): ISlidePage | undefined {
    return (
      this._snapshot.slides[this._snapshot.activeSlideId] ??
      this._snapshot.slides[this._snapshot.slideOrder[0]]
    );
  }

  getSlideElementsOrdered(slideId: string): ISlideElement[] {
    const slide = this._snapshot.slides[slideId];
    if (!slide) return [];
    return slide.elementOrder
      .map((id) => slide.elements[id])
      .filter((el): el is ISlideElement => Boolean(el));
  }

  getElement(slideId: string, elementId: string): ISlideElement | undefined {
    return this._snapshot.slides[slideId]?.elements[elementId];
  }

  /** Internal synchronous mutators invoked exclusively by IMutation handlers */
  __replaceSnapshot(nextSnapshot: ISlideUnitData, preserveUnitId = true): void {
    const unitId = preserveUnitId ? this._snapshot.id : nextSnapshot.id;
    const prevName = this._snapshot.name;
    const prevActive = this._snapshot.activeSlideId;
    this._snapshot = createDefaultSlideUnitData({
      ...Tools.deepClone(nextSnapshot),
      id: unitId,
      rev: (this._snapshot.rev ?? 1) + 1,
    });
    if (this._snapshot.name !== prevName) {
      this._name$.next(this._snapshot.name);
    }
    if (this._snapshot.activeSlideId !== prevActive) {
      this._activeSlideId$.next(this._snapshot.activeSlideId);
    }
    this._notifyChange();
  }

  __setActiveSlideId(slideId: string): boolean {
    if (!this._snapshot.slides[slideId]) return false;
    if (this._snapshot.activeSlideId === slideId) return true;
    this._snapshot.activeSlideId = slideId;
    this._activeSlideId$.next(slideId);
    this._notifyChange();
    return true;
  }

  private _notifyChange(): void {
    this._snapshotChanged$.next(this._snapshot);
  }
}

export { SlideUnitModel as SlideModel };
