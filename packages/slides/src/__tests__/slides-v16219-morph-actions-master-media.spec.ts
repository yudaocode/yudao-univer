import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  AddSlideElementCommand,
  AddSlidePageCommand,
  computeMorphInterpolatedSlide,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  cubicEaseInOut,
  exportAllSlidesToImages,
  exportPptxBytes,
  exportSlidePageToDataUrl,
  exportSlidesToPdfBytes,
  importPptxBytes,
  interpolateHexColor,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
  matchMorphSlidePairs,
  packZipSync,
  renderSlidePageToSvg,
  type SlideUnitModel,
  UniverSlidesPlugin,
  unpackZipSync,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlideShowSettingsCommand,
} from '../index';

describe('@yudaocode/univer-slides v1.6.219 — Morph engine, Action links, Master/Layout editor, Image exporter & Media', () => {
  it('matches cross-slide elements (!!morphName, identical id, unique signature) and interpolates geometry & RGB colors at t = 0, 0.5, 1', () => {
    const fromSlide: ISlidePage = {
      id: 'slide-from',
      title: '起始状态',
      layoutId: 'layout-blank',
      background: { type: 'solid', color: '#000000' },
      animations: [],
      elementOrder: ['el-morph-a', 'el-same-id', 'el-sig-star', 'el-only-from'],
      elements: {
        'el-morph-a': {
          id: 'el-morph-a',
          type: 'shape',
          name: '左侧卡片',
          morphName: '!!heroCard',
          shapeType: 'roundRect',
          x: 100,
          y: 80,
          width: 200,
          height: 100,
          rotation: 0,
          opacity: 1,
          cornerRadius: 8,
          fontSize: 16,
          fillColor: '#ff0000',
          strokeColor: '#00ff00',
          strokeWidth: 2,
          text: '阶段 1',
          textColor: '#ffffff',
        },
        'el-same-id': {
          id: 'el-same-id',
          type: 'text',
          name: '标题框',
          x: 60,
          y: 20,
          width: 400,
          height: 40,
          fontSize: 20,
          color: '#000000',
          text: '核心标题',
        },
        'el-sig-star': {
          id: 'el-sig-star',
          type: 'shape',
          name: '!!badgeStar',
          shapeType: 'star5',
          x: 500,
          y: 60,
          width: 40,
          height: 40,
          fillColor: '#f59e0b',
          strokeColor: '#b45309',
          strokeWidth: 1,
        },
        'el-only-from': {
          id: 'el-only-from',
          type: 'shape',
          shapeType: 'ellipse',
          x: 40,
          y: 400,
          width: 80,
          height: 80,
          opacity: 1,
          fillColor: '#64748b',
          strokeColor: '#334155',
          strokeWidth: 1,
        },
      },
    };

    const toSlide: ISlidePage = {
      id: 'slide-to',
      title: '目标状态',
      layoutId: 'layout-blank',
      background: { type: 'solid', color: '#ffffff' },
      transition: { type: 'morph', durationMs: 700 },
      animations: [],
      elementOrder: ['el-morph-b', 'el-same-id', 'el-sig-star-next', 'el-only-to', 'el-unique-hex'],
      elements: {
        'el-morph-b': {
          id: 'el-morph-b',
          type: 'shape',
          name: '右侧展开卡片',
          morphName: 'heroCard',
          shapeType: 'roundRect',
          x: 500,
          y: 180,
          width: 360,
          height: 220,
          rotation: 90,
          opacity: 0.6,
          cornerRadius: 24,
          fontSize: 28,
          fillColor: '#0000ff',
          strokeColor: '#0000ff',
          strokeWidth: 4,
          text: '阶段 2',
          textColor: '#000000',
        },
        'el-same-id': {
          id: 'el-same-id',
          type: 'text',
          name: '标题框',
          x: 160,
          y: 40,
          width: 600,
          height: 60,
          fontSize: 36,
          color: '#ffffff',
          text: '核心标题升级',
        },
        'el-sig-star-next': {
          id: 'el-sig-star-next',
          type: 'shape',
          name: '!!badgeStar',
          shapeType: 'star5',
          x: 700,
          y: 120,
          width: 80,
          height: 80,
          fillColor: '#10b981',
          strokeColor: '#047857',
          strokeWidth: 2,
        },
        'el-only-to': {
          id: 'el-only-to',
          type: 'shape',
          shapeType: 'diamond',
          x: 760,
          y: 380,
          width: 100,
          height: 100,
          opacity: 1,
          fillColor: '#2563eb',
          strokeColor: '#1d4ed8',
          strokeWidth: 1,
        },
        'el-unique-hex': {
          id: 'el-unique-hex',
          type: 'shape',
          shapeType: 'hexagon',
          x: 320,
          y: 360,
          width: 90,
          height: 90,
          opacity: 0.8,
          fillColor: '#8b5cf6',
          strokeColor: '#6d28d9',
          strokeWidth: 1,
        },
      },
    };

    // Add a unique hexagon on fromSlide with different id and no morphName to verify signature matching
    fromSlide.elements['el-hex-origin'] = {
      id: 'el-hex-origin',
      type: 'shape',
      shapeType: 'hexagon',
      x: 120,
      y: 360,
      width: 50,
      height: 50,
      opacity: 1,
      fillColor: '#ec4899',
      strokeColor: '#be185d',
      strokeWidth: 1,
    };
    fromSlide.elementOrder.push('el-hex-origin');

    const match = matchMorphSlidePairs(fromSlide, toSlide);
    expect(match.pairs.length).toBe(4);
    expect(match.pairs.find((p) => p.fromElement.id === 'el-morph-a')?.matchReason).toBe('morphName');
    expect(match.pairs.find((p) => p.fromElement.id === 'el-sig-star')?.matchReason).toBe('morphName');
    expect(match.pairs.find((p) => p.fromElement.id === 'el-same-id')?.matchReason).toBe('id');
    expect(match.pairs.find((p) => p.fromElement.id === 'el-hex-origin')?.matchReason).toBe('signature');
    expect(match.unmatchedFrom.map((e) => e.id)).toEqual(['el-only-from']);
    expect(match.unmatchedTo.map((e) => e.id)).toEqual(['el-only-to']);

    // Verify cubicEaseInOut & RGB color interpolation
    expect(cubicEaseInOut(0)).toBe(0);
    expect(cubicEaseInOut(0.5)).toBe(0.5);
    expect(cubicEaseInOut(1)).toBe(1);
    expect(cubicEaseInOut(0.25)).toBeLessThan(0.25);
    expect(cubicEaseInOut(0.75)).toBeGreaterThan(0.75);
    expect(interpolateHexColor('#ff0000', '#0000ff', 0.5)).toBe('#800080');

    // t = 0
    const atStart = computeMorphInterpolatedSlide(fromSlide, toSlide, 0);
    const startHero = atStart.elements['el-morph-b'] as ISlideShapeElement;
    expect(startHero.x).toBe(100);
    expect(startHero.y).toBe(80);
    expect(startHero.width).toBe(200);
    expect(startHero.height).toBe(100);
    expect(startHero.rotation).toBe(0);
    expect(startHero.cornerRadius).toBe(8);
    expect(startHero.fillColor).toBe('#ff0000');
    expect(atStart.elements['el-only-from'].opacity).toBe(1);
    expect(atStart.elements['el-only-to'].opacity).toBe(0);

    // t = 0.5
    const atMid = computeMorphInterpolatedSlide(fromSlide, toSlide, 0.5);
    const midHero = atMid.elements['el-morph-b'] as ISlideShapeElement;
    expect(midHero.x).toBe(300);
    expect(midHero.y).toBe(130);
    expect(midHero.width).toBe(280);
    expect(midHero.height).toBe(160);
    expect(midHero.rotation).toBe(45);
    expect(midHero.opacity).toBeCloseTo(0.8, 3);
    expect(midHero.cornerRadius).toBe(16);
    expect(midHero.fontSize).toBe(22);
    expect(midHero.fillColor).toBe('#800080');
    expect(midHero.strokeColor).toBe('#008080');

    const midText = atMid.elements['el-same-id'] as ISlideTextElement;
    expect(midText.fontSize).toBe(28);
    expect(midText.color).toBe('#808080');
    expect(atMid.elements['el-only-from'].opacity).toBeCloseTo(0.5, 3);
    expect(atMid.elements['el-only-to'].opacity).toBeCloseTo(0.5, 3);
    expect(atMid.background?.color).toBe('#808080');

    // t = 1
    const atEnd = computeMorphInterpolatedSlide(fromSlide, toSlide, 1);
    const endHero = atEnd.elements['el-morph-b'] as ISlideShapeElement;
    expect(endHero.x).toBe(500);
    expect(endHero.y).toBe(180);
    expect(endHero.width).toBe(360);
    expect(endHero.height).toBe(220);
    expect(endHero.rotation).toBe(90);
    expect(endHero.cornerRadius).toBe(24);
    expect(endHero.fillColor).toBe('#0000ff');
    expect(atEnd.elements['el-only-from'].opacity).toBe(0);
    expect(atEnd.elements['el-only-to'].opacity).toBe(1);
  });

  it('round-trips interactive element actions (<a:hlinkClick> + .rels internal/external), !!morphName, and <p159:morph> in .pptx OpenXML', async () => {
    const deck = createSampleExecutiveDeckData({ id: 'pptx-action-morph-1', name: '交互动作与平滑变形验证' });
    const s1 = deck.slides['slide-cover'];
    const s2 = deck.slides['slide-kpi-chart'];
    const s4Id = 'slide-table';

    // Configure Morph transition on Slide 2 + morphName on matching shapes
    s2.transition = { type: 'morph', durationMs: 650 };
    s1.elements['el-cover-badge'].morphName = 'quarterBadge';
    s2.elements['el-s2-kpi1'].morphName = '!!quarterBadge';

    // Action 1: Next slide jump button on Slide 1
    s1.elements['el-btn-next'] = {
      id: 'el-btn-next',
      type: 'shape',
      name: '下一页按钮',
      shapeType: 'rightArrow',
      x: 820,
      y: 470,
      width: 100,
      height: 40,
      fillColor: '#2563eb',
      strokeColor: '#60a5fa',
      strokeWidth: 1,
      text: '开始',
      action: {
        trigger: 'click',
        type: 'nextSlide',
        tooltip: '前往核心指标页',
      },
    };
    s1.elementOrder.push('el-btn-next');

    // Action 2: Internal jump to Slide 4 (`slide-table`) with hover trigger
    s1.elements['el-btn-jump-s4'] = {
      id: 'el-btn-jump-s4',
      type: 'shape',
      name: '直达明细表',
      shapeType: 'roundRect',
      x: 680,
      y: 470,
      width: 128,
      height: 40,
      fillColor: '#059669',
      strokeColor: '#34d399',
      strokeWidth: 1,
      text: '查看明细',
      action: {
        trigger: 'hover',
        type: 'slide',
        targetSlideId: s4Id,
        tooltip: '直达第 4 页明细表',
      },
    };
    s1.elementOrder.push('el-btn-jump-s4');

    // Action 3: External URL link on Slide 2 text box
    s2.elements['el-s2-title'].action = {
      trigger: 'click',
      type: 'url',
      url: 'https://univer.ai/docs/slides',
      tooltip: '打开在线文档',
    };

    const pptxBytes = await exportPptxBytes(deck);
    const zip = unpackZipSync(pptxBytes);
    const dec = new TextDecoder();

    const slide1Xml = dec.decode(zip.get('ppt/slides/slide1.xml')!);
    const slide1RelsXml = dec.decode(zip.get('ppt/slides/_rels/slide1.xml.rels')!);
    const slide2Xml = dec.decode(zip.get('ppt/slides/slide2.xml')!);
    const slide2RelsXml = dec.decode(zip.get('ppt/slides/_rels/slide2.xml.rels')!);

    // Verify OpenXML tags in slide1.xml, slide2.xml, and .rels
    expect(slide1Xml).toContain('name="!!quarterBadge"');
    expect(slide1Xml).toContain('action="ppaction://hlinkshowjump?jump=nextslide"');
    expect(slide1Xml).toContain('action="ppaction://hlinksldjump"');
    expect(slide1Xml).toContain('<a:hlinkHover');
    expect(slide1RelsXml).toContain('Target="slide4.xml"');

    expect(slide2Xml).toContain('<p159:morph option="byObject"/>');
    expect(slide2Xml).toContain('name="!!quarterBadge"');
    expect(slide2RelsXml).toContain('Target="https://univer.ai/docs/slides"');
    expect(slide2RelsXml).toContain('TargetMode="External"');

    // Round-trip import
    const imported = await importPptxBytes(pptxBytes);
    const impS1 = imported.slides[imported.slideOrder[0]];
    const impS2 = imported.slides[imported.slideOrder[1]];
    const impS4Id = imported.slideOrder[3];

    expect(impS2.transition?.type).toBe('morph');
    expect(impS1.elements['el-cover-badge'].morphName).toBe('quarterBadge');
    expect(impS1.elements['el-cover-badge'].name).toBe('季度徽章');
    expect(impS2.elements['el-s2-kpi1'].morphName).toBe('quarterBadge');

    expect(impS1.elements['el-btn-next'].action).toEqual({
      trigger: 'click',
      type: 'nextSlide',
      tooltip: '前往核心指标页',
    });
    expect(impS1.elements['el-btn-jump-s4'].action).toEqual({
      trigger: 'hover',
      type: 'slide',
      targetSlideId: impS4Id,
      tooltip: '直达第 4 页明细表',
    });
    expect(impS2.elements['el-s2-title'].action).toEqual({
      trigger: 'click',
      type: 'url',
      url: 'https://univer.ai/docs/slides',
      tooltip: '打开在线文档',
    });

    // Also verify pure OpenXML import when `descr` metadata is absent (external PowerPoint file simulation)
    const strippedSlide2Xml = slide2Xml.replace(/\sdescr="[^"]*"/g, '');
    const repackedEntries = Array.from(zip.entries()).map(([name, content]) => ({
      name,
      content: name === 'ppt/slides/slide2.xml' ? strippedSlide2Xml : content,
    }));
    const externalImported = await importPptxBytes(packZipSync(repackedEntries));
    const extS2 = externalImported.slides[externalImported.slideOrder[1]];
    expect(extS2.transition?.type).toBe('morph');
    const morphShape = Object.values(extS2.elements).find((e) => e.morphName === 'quarterBadge');
    expect(morphShape).toBeDefined();
    const urlText = Object.values(extS2.elements).find((e) => e.action?.type === 'url');
    expect(urlText?.action?.url).toBe('https://univer.ai/docs/slides');
  });

  it('executes UpdateSlideMasterCommand & UpdateSlideLayoutCommand, cascades master elements to SVG/PDF/PPTX, and supports Undo/Redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const model = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createDefaultSlideUnitData({ id: 'master-unit-1', name: '母版级联验证' })
    );

    // Add a content slide bound to `titleAndContent`
    commandService.syncExecuteCommand(AddSlidePageCommand.id, {
      unitId: 'master-unit-1',
      layoutId: 'titleAndContent',
      title: '业务分析页',
    });
    const contentSlideId = model.getActiveSlideId();

    // Update Master: global badge element + custom footer + soft slate background + theme font
    expect(
      commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId: 'master-unit-1',
        patch: {
          name: '集团统一品牌母版',
          background: { type: 'solid', color: '#f1f5f9' },
          footerText: '集团战略部 · 内部机密 2026',
          theme: {
            colors: {
              ...model.getTheme().colors,
              primary: '#0f766e',
            },
          },
          masterElements: [
            {
              id: 'master-watermark-1',
              type: 'shape',
              name: '品牌角标',
              shapeType: 'roundRect',
              x: 800,
              y: 14,
              width: 140,
              height: 28,
              fillColor: '#0f766e',
              strokeColor: '#14b8a6',
              strokeWidth: 1,
              text: 'BRAND-LOGO',
              textColor: '#ffffff',
              fontSize: 12,
              fontWeight: 'bold',
            },
          ],
        },
      })
    ).toBe(true);

    expect(model.getMasters()[0].name).toBe('集团统一品牌母版');
    expect(model.getMasters()[0].masterElements?.length).toBe(1);
    expect(model.getSlide(contentSlideId)?.background?.color).toBe('#f1f5f9');

    // Verify Master elements & footer cascade into SVG behind slide elements
    const snap = model.save();
    const contentSlide = snap.slides[contentSlideId];
    const svg = renderSlidePageToSvg(contentSlide, snap, 2);
    const brandIdx = svg.indexOf('BRAND-LOGO');
    const slideTitleEl = Object.values(contentSlide.elements).find((e) => e.placeholderRole === 'title') as ISlideTextElement;
    const titleIdx = svg.indexOf(slideTitleEl.text);
    expect(brandIdx).toBeGreaterThan(0);
    expect(titleIdx).toBeGreaterThan(brandIdx); // Master element rendered behind slide elements!
    expect(svg).toContain('集团战略部 · 内部机密 2026');

    // Verify PDF export renders cleanly with Master elements & footer
    const pdfBytes = await exportSlidesToPdfBytes(snap);
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(2);

    // Verify PPTX export & import preserves Master elements & footer
    const pptxBytes = await exportPptxBytes(snap);
    const reimported = await importPptxBytes(pptxBytes);
    expect(reimported.masters[0].name).toBe('集团统一品牌母版');
    expect(reimported.masters[0].footerText).toBe('集团战略部 · 内部机密 2026');
    expect(reimported.masters[0].masterElements?.[0]?.id).toBe('master-watermark-1');

    // Update `titleAndContent` layout placeholder positions and verify cascade to `contentSlideId`
    const tcLayout = model.getLayouts().find((l) => l.type === 'titleAndContent')!;
    const updatedPlaceholders = tcLayout.placeholders.map((slot) =>
      slot.role === 'title' ? { ...slot, x: 88, y: 48, width: 760 } : slot
    );
    expect(
      commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
        unitId: 'master-unit-1',
        layoutId: 'titleAndContent',
        patch: {
          name: '定制标题与内容版式',
          placeholders: updatedPlaceholders,
        },
      })
    ).toBe(true);

    const updatedTitleEl = Object.values(model.getSlide(contentSlideId)!.elements).find(
      (e) => e.placeholderRole === 'title'
    )!;
    expect(updatedTitleEl.x).toBe(88);
    expect(updatedTitleEl.y).toBe(48);
    expect(updatedTitleEl.width).toBe(760);

    // Undo Layout update -> Undo Master update -> Redo Master update
    await commandService.executeCommand(UndoCommand.id);
    const revertedTitleEl = Object.values(model.getSlide(contentSlideId)!.elements).find(
      (e) => e.placeholderRole === 'title'
    )!;
    expect(revertedTitleEl.x).toBe(56);

    await commandService.executeCommand(UndoCommand.id);
    expect(model.getMasters()[0].masterElements ?? []).toHaveLength(0);

    await commandService.executeCommand(RedoCommand.id);
    expect(model.getMasters()[0].masterElements).toHaveLength(1);

    univer.dispose();
  });

  it('exports single & batch slide images, supports video/audio media elements, and updates slideshow rehearsal settings', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);

    const deck = univerAPI.createSlideDeck(
      createSampleExecutiveDeckData({ id: 'media-img-deck', name: '媒体与图片导出测试' })
    );

    const activePage = deck.getActiveSlide()!;
    const videoEl = activePage.addElement('video', {
      name: '季度发布会视频',
      src: 'https://example.com/keynote.mp4',
      poster: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      autoPlay: true,
      loop: false,
      muted: true,
      startTimeSec: 5,
      endTimeSec: 45,
    } as Partial<ISlideMediaElement>) as ISlideMediaElement;

    const audioEl = activePage.addElement('audio', {
      name: '开场背景音乐',
      src: 'https://example.com/bgm.mp3',
      autoPlay: true,
      loop: true,
    } as Partial<ISlideMediaElement>) as ISlideMediaElement;

    expect(videoEl.type).toBe('video');
    expect(videoEl.autoPlay).toBe(true);
    expect(videoEl.startTimeSec).toBe(5);
    expect(audioEl.type).toBe('audio');
    expect(audioEl.loop).toBe(true);

    // Update SlideShow Settings via Command & Facade
    expect(
      commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
        unitId: deck.getId(),
        patch: {
          autoAdvanceDefaultMs: 3500,
          loopContinuously: true,
          showMediaControls: true,
        },
      })
    ).toBe(true);
    expect(deck.getSnapshot().slideshowSettings).toEqual({
      autoAdvanceDefaultMs: 3500,
      loopContinuously: true,
      showMediaControls: true,
    });

    // Headless Node image export returns crisp high-DPI SVG Data URLs cleanly
    const snap = deck.getSnapshot();
    const singleUrl = await exportSlidePageToDataUrl(snap, activePage.getId(), {
      format: 'png',
      scale: 2,
    });
    expect(singleUrl.startsWith('data:image/svg+xml;base64,')).toBe(true);
    const decodedSvg = Buffer.from(singleUrl.split(',')[1], 'base64').toString('utf8');
    expect(decodedSvg).toContain('width="1920"');
    expect(decodedSvg).toContain('height="1080"');
    expect(decodedSvg).toContain('季度发布会视频');
    expect(decodedSvg).toContain('VIDEO');
    expect(decodedSvg).toContain('AUDIO');

    // Batch export excludes hidden slides by default
    snap.slides['slide-smartart'].hidden = true;
    const batchItems = await exportAllSlidesToImages(snap, { format: 'png', scale: 2 });
    expect(batchItems.length).toBe(3);
    expect(batchItems[0].widthPx).toBe(1920);
    expect(batchItems[0].heightPx).toBe(1080);

    // Verify browser <canvas> rasterization path using lightweight DOM stubs
    const origDoc = globalThis.document;
    const origImg = globalThis.Image;
    const origCanvas = globalThis.HTMLCanvasElement;
    try {
      const fillRect = vi.fn();
      const drawImage = vi.fn();
      (globalThis as Record<string, unknown>).HTMLCanvasElement = class MockCanvas {};
      (globalThis as Record<string, unknown>).document = {
        createElement: (tag: string) => {
          if (tag === 'canvas') {
            return {
              width: 0,
              height: 0,
              getContext: () => ({ fillStyle: '', fillRect, drawImage }),
              toDataURL: (mime: string) => `data:${mime};base64,RASTERIZED_MOCK`,
            };
          }
          return {};
        },
      };
      (globalThis as Record<string, unknown>).Image = class MockImage {
        onload: (() => void) | null = null;
        onerror: (() => void) | null = null;
        set src(_v: string) {
          if (this.onload) this.onload();
        }
      };

      const pngUrl = await deck.exportSlideImage(activePage.getId(), { format: 'png', scale: 2 });
      expect(pngUrl).toBe('data:image/png;base64,RASTERIZED_MOCK');
      expect(drawImage).toHaveBeenCalledTimes(1);

      const jpegUrl = await deck.exportSlideImage(activePage.getId(), {
        format: 'jpeg',
        scale: 2,
        quality: 0.85,
      });
      expect(jpegUrl).toBe('data:image/jpeg;base64,RASTERIZED_MOCK');
      expect(fillRect).toHaveBeenCalledWith(0, 0, 1920, 1080);
    } finally {
      (globalThis as Record<string, unknown>).document = origDoc;
      (globalThis as Record<string, unknown>).Image = origImg;
      (globalThis as Record<string, unknown>).HTMLCanvasElement = origCanvas;
    }

    // Verify PDF & PPTX round-trip for video/audio media & slideshowSettings
    const pdfBytes = await deck.exportPdf();
    expect(new TextDecoder().decode(pdfBytes.subarray(0, 5))).toBe('%PDF-');

    const pptxBytes = await deck.exportPptx();
    const zip = unpackZipSync(pptxBytes);
    const presPropsXml = new TextDecoder().decode(zip.get('ppt/presProps.xml')!);
    expect(presPropsXml).toContain('<p:showPr loop="1"/>');

    const imported = await importPptxBytes(pptxBytes);
    expect(imported.slideshowSettings?.loopContinuously).toBe(true);
    expect(imported.slideshowSettings?.autoAdvanceDefaultMs).toBe(3500);
    const impS1 = imported.slides[imported.slideOrder[0]];
    const impVideo = Object.values(impS1.elements).find((e) => e.type === 'video') as ISlideMediaElement;
    const impAudio = Object.values(impS1.elements).find((e) => e.type === 'audio') as ISlideMediaElement;
    expect(impVideo.src).toBe('https://example.com/keynote.mp4');
    expect(impVideo.startTimeSec).toBe(5);
    expect(impAudio.src).toBe('https://example.com/bgm.mp3');
    expect(impAudio.loop).toBe(true);

    univer.dispose();
  });
});
