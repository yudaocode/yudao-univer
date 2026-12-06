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
import { describe, expect, it } from 'vitest';
import { FSlideMedia } from '../facade';
import {
  checkSlideDeckSpellingAndTerms,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  DeleteSlideElementsCommand,
  evaluateMotionPathPoint,
  exportPptxBytes,
  importPptxBytes,
  type ISlideAnimation,
  type ISlideMediaElement,
  type ISlideShapeElement,
  type ISlideSmartArtElement,
  type ISlideTableElement,
  type ISlideTextElement,
  type ISlideUnitData,
  packZipSync,
  type SlideUnitModel,
  UniverSlidesPlugin,
  unpackZipSync,
} from '../index';

function createWave4DSlidesTestBed(initial?: Partial<ISlideUnitData>) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverSlidesPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const injector = univer.__getInjector();
  const instanceService = injector.get(IUniverInstanceService);
  const commandService = injector.get(ICommandService);
  const unit = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
    UniverInstanceType.UNIVER_SLIDE,
    initial ?? createDefaultSlideUnitData({ id: 'deck-wave-4d', name: 'Wave 4D Deck' })
  );
  return { univer, univerAPI, injector, commandService, unit };
}

describe('@yudaocode/univer-slides Wave 4D — Motion Path Animations, Object Click Triggers, Media Trim/Fade/Bookmarks & Deck Spelling/Term Check', () => {
  it('interpolates SVG & OOXML motion paths accurately via evaluateMotionPathPoint across lines, arcs, loops, and curves', () => {
    // 1. Linear pt path + boundary clamping
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', -0.5)).toEqual({ dx: 0, dy: 0 });
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', 0)).toEqual({ dx: 0, dy: 0 });
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', 0.25)).toEqual({ dx: 50, dy: 25 });
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', 0.5)).toEqual({ dx: 100, dy: 50 });
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', 1)).toEqual({ dx: 200, dy: 100 });
    expect(evaluateMotionPathPoint('M 0 0 L 200 100', 1.8)).toEqual({ dx: 200, dy: 100 });

    // 2. Normalized 0..1 OOXML path with trailing E marker
    expect(evaluateMotionPathPoint('M 0 0 L 0.5 0.25 E', 0.5)).toEqual({ dx: 0.25, dy: 0.125 });
    expect(evaluateMotionPathPoint('M 0.1 0.2 L 0.5 0.6 E', 0)).toEqual({ dx: 0.1, dy: 0.2 });
    expect(evaluateMotionPathPoint('M 0.1 0.2 L 0.5 0.6 E', 1)).toEqual({ dx: 0.5, dy: 0.6 });

    // 3. Closed square loop with H / V / Z commands (arc-length parameterized: perimeter = 400)
    const squareLoop = 'M 0 0 H 100 V 100 H 0 Z';
    expect(evaluateMotionPathPoint(squareLoop, 0)).toEqual({ dx: 0, dy: 0 });
    expect(evaluateMotionPathPoint(squareLoop, 0.25)).toEqual({ dx: 100, dy: 0 });
    expect(evaluateMotionPathPoint(squareLoop, 0.5)).toEqual({ dx: 100, dy: 100 });
    expect(evaluateMotionPathPoint(squareLoop, 0.75)).toEqual({ dx: 0, dy: 100 });
    expect(evaluateMotionPathPoint(squareLoop, 1)).toEqual({ dx: 0, dy: 0 });

    // 4. Symmetric Quadratic & Cubic Bezier arcs
    const quadMid = evaluateMotionPathPoint('M 0 0 Q 100 -100 200 0', 0.5);
    expect(quadMid.dx).toBeCloseTo(100, 2);
    expect(quadMid.dy).toBeCloseTo(-50, 2);

    const cubicMid = evaluateMotionPathPoint('M 0 0 C 0 -100 200 -100 200 0', 0.5);
    expect(cubicMid.dx).toBeCloseTo(100, 2);
    expect(cubicMid.dy).toBeCloseTo(-75, 2);

    // 5. Semicircle SVG Elliptical Arc (`A rx ry rot largeArc sweep x y`)
    const arcMid = evaluateMotionPathPoint('M 0 0 A 50 50 0 0 1 100 0', 0.5);
    expect(arcMid.dx).toBeCloseTo(50, 1);
    expect(arcMid.dy).toBeCloseTo(-50, 1);

    // 6. Empty / degenerate inputs
    expect(evaluateMotionPathPoint('', 0.5)).toEqual({ dx: 0, dy: 0 });
    expect(evaluateMotionPathPoint('M 12 34', 0.5)).toEqual({ dx: 12, dy: 34 });
  });

  it('supports motionPath animations, interactive triggerElementId, slide duplication remapping, and <p:animMotion> .pptx round-trip', async () => {
    const { univer, univerAPI, commandService, unit } = createWave4DSlidesTestBed();
    const deck = univerAPI.getActiveSlideDeck()!;
    const page = deck.getActiveSlide()!;
    const slideId = page.getId();

    const triggerBtn = page.addElement('shape', {
      id: 'btn-trigger-a',
      name: 'Play Orbit Button',
      shapeType: 'roundRect',
      x: 80,
      y: 420,
      width: 150,
      height: 44,
      text: 'Launch Rocket',
    } as Partial<ISlideShapeElement>)!;

    const rocketShape = page.addElement('shape', {
      id: 'shape-rocket-b',
      name: 'Rocket Card',
      shapeType: 'rightArrow',
      x: 120,
      y: 220,
      width: 140,
      height: 60,
      text: 'Stage 1',
    } as Partial<ISlideShapeElement>)!;

    const badgeShape = page.addElement('shape', {
      id: 'shape-badge-c',
      name: 'Orbit Badge',
      shapeType: 'star5',
      x: 420,
      y: 180,
      width: 72,
      height: 72,
      text: 'KPI',
    } as Partial<ISlideShapeElement>)!;

    const animations: ISlideAnimation[] = [
      {
        id: 'anim-line-main',
        elementId: rocketShape.id,
        category: 'motionPath',
        effect: 'motionLine',
        trigger: 'onClick',
        durationMs: 800,
        delayMs: 50,
        motionPathSvg: 'M 0 0 L 0.35 0',
      },
      {
        id: 'anim-arc-interactive',
        elementId: rocketShape.id,
        category: 'motionPath',
        effect: 'motionArc',
        trigger: 'onClick',
        durationMs: 1100,
        delayMs: 0,
        motionPathSvg: 'M 0 0 Q 140 -90 280 0',
        triggerElementId: triggerBtn.id,
      },
      {
        id: 'anim-loop-interactive',
        elementId: badgeShape.id,
        category: 'motionPath',
        effect: 'motionLoop',
        trigger: 'withPrevious',
        durationMs: 950,
        delayMs: 100,
        motionPathSvg: 'M 0 0 C 60 -50 60 50 0 0 Z',
        triggerElementId: triggerBtn.id,
      },
    ];

    expect(page.setAnimations(animations)).toBe(true);
    expect(page.getAnimations()).toHaveLength(3);
    expect(page.getAnimations()[1].triggerElementId).toBe('btn-trigger-a');

    // Export .pptx and verify <p:animMotion path="..."> & <p:seq ... nodeType="interactiveSeq">
    const pptxBytes = await exportPptxBytes(unit.save());
    const zipEntries = unpackZipSync(pptxBytes);
    const slide1Xml = new TextDecoder().decode(zipEntries.get('ppt/slides/slide1.xml')!);

    expect(slide1Xml).toContain('presetClass="path"');
    expect(slide1Xml).toContain('<p:animMotion path="M 0 0 L 0.35 0"');
    expect(slide1Xml).toContain('<p:animMotion path="M 0 0 Q 140 -90 280 0"');
    expect(slide1Xml).toContain('<p:animMotion path="M 0 0 C 60 -50 60 50 0 0 Z"');
    expect(slide1Xml).toContain('nodeType="interactiveSeq"');
    expect(slide1Xml).toContain('evt="onClick"');

    // Round-trip import with metadata intact
    const reimported = await importPptxBytes(pptxBytes);
    const reSlide = reimported.slides[reimported.slideOrder[0]];
    expect(reSlide.animations).toHaveLength(3);
    const reInteractiveArc = reSlide.animations.find((a) => a.effect === 'motionArc')!;
    expect(reInteractiveArc.category).toBe('motionPath');
    expect(reInteractiveArc.motionPathSvg).toBe('M 0 0 Q 140 -90 280 0');
    expect(reInteractiveArc.triggerElementId).toBe('btn-trigger-a');
    expect(reInteractiveArc.elementId).toBe('shape-rocket-b');

    // Pure OpenXML import without `descr` metadata (simulating external PowerPoint file)
    const strippedXml = slide1Xml.replace(/\sdescr="[^"]*"/g, '');
    const strippedZip = packZipSync(
      Array.from(zipEntries.entries()).map(([name, content]) => ({
        name,
        content: name === 'ppt/slides/slide1.xml' ? strippedXml : content,
      }))
    );
    const extImported = await importPptxBytes(strippedZip);
    const extSlide = extImported.slides[extImported.slideOrder[0]];
    expect(extSlide.animations).toHaveLength(3);
    const extTriggerShape = Object.values(extSlide.elements).find(
      (e) => e.name === 'Play Orbit Button'
    )!;
    const extRocketShape = Object.values(extSlide.elements).find((e) => e.name === 'Rocket Card')!;
    const extArc = extSlide.animations.find((a) => a.effect === 'motionArc')!;
    expect(extArc.category).toBe('motionPath');
    expect(extArc.motionPathSvg).toBe('M 0 0 Q 140 -90 280 0');
    expect(extArc.elementId).toBe(extRocketShape.id);
    expect(extArc.triggerElementId).toBe(extTriggerShape.id);

    // Duplicating slide remaps triggerElementId to the new trigger shape ID
    const dupPage = deck.duplicateSlide(slideId)!;
    const dupAnims = dupPage.getAnimations();
    const dupTriggerAnim = dupAnims.find((a) => a.effect === 'motionArc')!;
    expect(dupTriggerAnim.triggerElementId).toBeDefined();
    expect(dupTriggerAnim.triggerElementId).not.toBe('btn-trigger-a');
    expect(dupPage.getData()!.elements[dupTriggerAnim.triggerElementId!]).toBeDefined();

    // Deleting the trigger element on original slide clears triggerElementId without dropping target animation
    expect(
      commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementIds: ['btn-trigger-a'],
      })
    ).toBe(true);
    const remainingAnims = unit.getSlide(slideId)!.animations;
    expect(remainingAnims).toHaveLength(3);
    expect(remainingAnims.find((a) => a.id === 'anim-arc-interactive')?.triggerElementId).toBeUndefined();

    univer.dispose();
  });

  it('manages audio/video trim, fade in/out, volume & bookmarks via FSlideMedia and round-trips <p14:media><p14:trim> in .pptx', async () => {
    const { univer, univerAPI, commandService } = createWave4DSlidesTestBed();
    const deck = univerAPI.getActiveSlideDeck()!;
    const page = deck.getActiveSlide()!;

    const videoEl = page.addElement('video', {
      id: 'vid-keynote',
      name: 'Product Demo Video',
      src: 'https://cdn.example.com/demo.mp4',
      autoPlay: false,
      volume: 0.85,
    } as Partial<ISlideMediaElement>) as ISlideMediaElement;

    const audioEl = page.addElement('audio', {
      id: 'aud-narration',
      name: 'Voiceover Track',
      src: 'https://cdn.example.com/voiceover.mp3',
      trimStartSec: 1.5,
      trimEndSec: 24.25,
      fadeInMs: 400,
      fadeOutMs: 800,
      volume: 0.7,
      bookmarks: [{ id: 'bmk-init', timeSec: 5, label: 'Opening Hook' }],
    } as Partial<ISlideMediaElement>) as ISlideMediaElement;

    expect(audioEl.trimStartSec).toBe(1.5);
    expect(audioEl.trimEndSec).toBe(24.25);
    expect(audioEl.fadeInMs).toBe(400);
    expect(audioEl.bookmarks).toHaveLength(1);

    // FSlideMedia Facade operations
    const fVideo = page.getMediaById(videoEl.id)!;
    expect(fVideo).toBeInstanceOf(FSlideMedia);
    expect(page.getPageElementById(videoEl.id)).toBeInstanceOf(FSlideMedia);
    expect(page.getMediaById('non-existent')).toBeNull();

    expect(fVideo.setTrim(3.25, 42.5)).toBe(true);
    expect(fVideo.getTrim()).toEqual({ trimStartSec: 3.25, trimEndSec: 42.5 });

    expect(fVideo.setFade(600, 1200)).toBe(true);
    expect(fVideo.getFade()).toEqual({ fadeInMs: 600, fadeOutMs: 1200 });

    expect(fVideo.setVolume(0.65)).toBe(true);
    expect(fVideo.getVolume()).toBe(0.65);

    const bmk2 = fVideo.addBookmark(28.4, 'Live Architecture Walkthrough', 'bmk-arch');
    const bmk1 = fVideo.addBookmark(8.2, 'Chapter 1: Metrics Overview', 'bmk-metrics');
    expect(bmk1).not.toBeNull();
    expect(bmk2).not.toBeNull();

    // Bookmarks are ordered chronologically by timeSec
    const bookmarks = fVideo.getBookmarks();
    expect(bookmarks).toEqual([
      { id: 'bmk-metrics', timeSec: 8.2, label: 'Chapter 1: Metrics Overview' },
      { id: 'bmk-arch', timeSec: 28.4, label: 'Live Architecture Walkthrough' },
    ]);

    // Undo / Redo bookmark addition
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect(fVideo.getBookmarks()).toHaveLength(1);
    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect(fVideo.getBookmarks()).toHaveLength(2);

    // Export .pptx and verify <p14:media><p14:trim st="..." end="..."/> + <p14:fade> + <p14:bmkLst>
    const pptxBytes = await deck.exportPptx();
    const zipEntries = unpackZipSync(pptxBytes);
    const slide1Xml = new TextDecoder().decode(zipEntries.get('ppt/slides/slide1.xml')!);

    expect(slide1Xml).toContain('<p14:media><p14:trim st="3250" end="42500"/>');
    expect(slide1Xml).toContain('<p14:fade in="600" out="1200"/>');
    expect(slide1Xml).toContain('<p14:bmk name="Chapter 1: Metrics Overview" time="8200" id="bmk-metrics"/>');
    expect(slide1Xml).toContain('<p14:bmk name="Live Architecture Walkthrough" time="28400" id="bmk-arch"/>');
    expect(slide1Xml).toContain('<p14:vol val="65000"/>');
    expect(slide1Xml).toContain('<a:videoFile');
    expect(slide1Xml).toContain('<a:audioFile');

    // Re-import with metadata intact
    const imported = await importPptxBytes(pptxBytes);
    const impSlide = imported.slides[imported.slideOrder[0]];
    const impVideo = impSlide.elements['vid-keynote'] as ISlideMediaElement;
    expect(impVideo.type).toBe('video');
    expect(impVideo.trimStartSec).toBe(3.25);
    expect(impVideo.trimEndSec).toBe(42.5);
    expect(impVideo.fadeInMs).toBe(600);
    expect(impVideo.fadeOutMs).toBe(1200);
    expect(impVideo.volume).toBe(0.65);
    expect(impVideo.bookmarks).toEqual([
      { id: 'bmk-metrics', timeSec: 8.2, label: 'Chapter 1: Metrics Overview' },
      { id: 'bmk-arch', timeSec: 28.4, label: 'Live Architecture Walkthrough' },
    ]);

    // Pure OpenXML import with `descr` metadata stripped
    const strippedXml = slide1Xml.replace(/\sdescr="[^"]*"/g, '');
    const strippedZip = packZipSync(
      Array.from(zipEntries.entries()).map(([name, content]) => ({
        name,
        content: name === 'ppt/slides/slide1.xml' ? strippedXml : content,
      }))
    );
    const extImported = await importPptxBytes(strippedZip);
    const extSlide = extImported.slides[extImported.slideOrder[0]];
    const extVideo = Object.values(extSlide.elements).find(
      (e): e is ISlideMediaElement => e.type === 'video'
    )!;
    const extAudio = Object.values(extSlide.elements).find(
      (e): e is ISlideMediaElement => e.type === 'audio'
    )!;
    expect(extVideo).toBeDefined();
    expect(extVideo.src).toBe('https://cdn.example.com/demo.mp4');
    expect(extVideo.trimStartSec).toBe(3.25);
    expect(extVideo.trimEndSec).toBe(42.5);
    expect(extVideo.fadeInMs).toBe(600);
    expect(extVideo.fadeOutMs).toBe(1200);
    expect(extVideo.bookmarks).toHaveLength(2);
    expect(extAudio.trimStartSec).toBe(1.5);
    expect(extAudio.trimEndSec).toBe(24.25);

    expect(fVideo.removeBookmark('bmk-metrics')).toBe(true);
    expect(fVideo.getBookmarks()).toHaveLength(1);
    expect(fVideo.clearBookmarks()).toBe(true);
    expect(fVideo.getBookmarks()).toEqual([]);

    univer.dispose();
  });

  it('checks deck spelling, repeated words, unclosed brackets/quotes, brand glossary terms, and speaker notes across elements, tables, SmartArt & groups', () => {
    // 1. Clean sample executive deck passes with zero false positives (urls, ${} dataset tokens, contractions)
    const cleanSample = createSampleExecutiveDeckData({ id: 'clean-deck' });
    const cleanReport = checkSlideDeckSpellingAndTerms(cleanSample);
    expect(cleanReport.passed).toBe(true);
    expect(cleanReport.issueCount).toBe(0);

    // 2. Multi-slide deck containing issues across elements, groups, tables, SmartArt, and speaker notes
    const { univer, univerAPI } = createWave4DSlidesTestBed(
      createDefaultSlideUnitData({ id: 'spell-deck', name: 'Spelling & Glossary QA' })
    );
    const deck = univerAPI.getActiveSlideDeck()!;
    const slide1 = deck.getActiveSlide()!;
    slide1.setTitle('Annual Business Strategy');
    slide1.setSpeakerNotes(
      'Welcome everyone! Remember to recieve Q4 feedback from Acme Corp before launch [draft metric]. TBD'
    );

    // Clear default layout elements on slide1 for deterministic assertions
    const defaultIds = slide1.getElements().map((e) => e.id);
    if (defaultIds.length > 0) slide1.deleteElements(defaultIds);

    // Text box with common typo (`Teh`, `presentaion`), repeated word (`the the`), and valid contraction (`don't`)
    slide1.addElement('text', {
      id: 'txt-main',
      text: "Teh presentaion highlights the the Q4 growth plan and we don't compromise quality.",
    } as Partial<ISlideTextElement>);

    // Two shapes grouped together -> one has unclosed bracket `(USD million` and inconsistent glossary `javascript`
    slide1.addElement('shape', {
      id: 'grp-shape-1',
      shapeType: 'roundRect',
      x: 80,
      y: 180,
      width: 220,
      height: 80,
      text: 'Powered by javascript SDK (v2.0',
    } as Partial<ISlideShapeElement>);

    slide1.addElement('shape', {
      id: 'grp-shape-2',
      shapeType: 'roundRect',
      x: 340,
      y: 180,
      width: 220,
      height: 80,
      text: ' exported to PowerPoint seamlessly',
    } as Partial<ISlideShapeElement>);

    const group = slide1.groupElements(['grp-shape-1', 'grp-shape-2'], 'SDK Group')!;
    expect(group).not.toBeNull();

    // Slide 2: Table cell with unclosed quote + SmartArt with auto-detected brand casing mismatch (`Powerpoint` vs Slide 1 `PowerPoint`) + empty speaker notes
    const slide2 = deck.appendSlide('blank', 'Execution Matrix')!;
    slide2.setSpeakerNotes('');

    slide2.addElement('table', {
      id: 'tbl-metrics',
      rows: 2,
      cols: 2,
      colWidths: [200, 200],
      rowHeights: [40, 40],
      cells: [
        [{ text: 'Region' }, { text: 'Commentary' }],
        [{ text: 'APAC' }, { text: 'Seperate enterprise tier "Enterprise Plus' }],
      ],
    } as Partial<ISlideTableElement>);

    slide2.addElement('smartArt', {
      id: 'sa-roadmap',
      layout: 'process',
      title: 'Delivery Pipeline',
      items: [
        { id: 'sa-1', title: 'Author in PowerPoint', subtitle: 'Canonical casing' },
        { id: 'sa-2', title: 'Sync with Powerpoint', subtitle: 'Definately automated' },
      ],
    } as Partial<ISlideSmartArtElement>);

    const report = deck.checkSpellingAndTerms({
      customGlossary: {
        javascript: 'JavaScript',
        'acme corp': 'AcmeCloud',
      },
      requireSpeakerNotes: true,
    });

    expect(report.passed).toBe(false);
    expect(report.issueCount).toBeGreaterThanOrEqual(10);

    // Typos with casing preservation (`Teh` -> `The`, `presentaion` -> `presentation`, `Seperate` -> `Separate`, `Definately` -> `Definitely`, `recieve` -> `receive`)
    const typos = report.issues.filter((i) => i.code === 'SPELLING_TYPO');
    expect(typos.find((i) => i.found === 'Teh')?.suggestion).toBe('The');
    expect(typos.find((i) => i.found === 'presentaion')?.suggestion).toBe('presentation');
    expect(typos.find((i) => i.found === 'Seperate' && i.target === 'tableCell')).toMatchObject({
      elementId: 'tbl-metrics',
      row: 1,
      col: 1,
      suggestion: 'Separate',
    });
    expect(typos.find((i) => i.found === 'Definately' && i.target === 'smartArt')).toMatchObject({
      elementId: 'sa-roadmap',
      suggestion: 'Definitely',
    });
    expect(typos.find((i) => i.found === 'recieve' && i.target === 'notes')?.suggestion).toBe(
      'receive'
    );

    // Repeated words (`the the` -> `the`)
    expect(report.byCode.REPEATED_WORD).toBe(1);
    expect(report.issues.find((i) => i.code === 'REPEATED_WORD')).toMatchObject({
      elementId: 'txt-main',
      found: 'the the',
      suggestion: 'the',
    });

    // Unclosed bracket inside group child & unclosed quote inside table cell (while `don't` was NOT flagged!)
    const unclosed = report.issues.filter((i) => i.code === 'UNCLOSED_BRACKET_OR_QUOTE');
    expect(
      unclosed.some(
        (i) => i.elementId === 'grp-shape-1' && i.groupId === group.getId() && i.found === '('
      )
    ).toBe(true);
    expect(
      unclosed.some(
        (i) => i.target === 'tableCell' && i.elementId === 'tbl-metrics' && i.found === '"'
      )
    ).toBe(true);
    expect(unclosed.some((i) => i.elementId === 'txt-main')).toBe(false);

    // Custom glossary (`javascript` -> `JavaScript`, `Acme Corp` -> `AcmeCloud`) + auto mixedCase brand (`Powerpoint` -> `PowerPoint`)
    const terms = report.issues.filter((i) => i.code === 'INCONSISTENT_TERM');
    expect(
      terms.find((i) => i.found === 'javascript' && i.groupId === group.getId())?.suggestion
    ).toBe('JavaScript');
    expect(terms.find((i) => i.found === 'Acme Corp' && i.target === 'notes')?.suggestion).toBe(
      'AcmeCloud'
    );
    expect(terms.find((i) => i.found === 'Powerpoint' && i.target === 'smartArt')?.suggestion).toBe(
      'PowerPoint'
    );

    // Speaker note draft markers (`[draft metric]`, `TBD`) on Slide 1 + missing speaker notes on Slide 2
    const noteIssues = report.issues.filter((i) => i.code === 'SPEAKER_NOTE_ISSUE');
    expect(noteIssues.some((i) => i.slideId === slide1.getId() && i.found === 'TBD')).toBe(true);
    expect(noteIssues.some((i) => i.slideId === slide2.getId() && i.target === 'notes')).toBe(true);

    // Filtering with ignoreWords & slideId
    const filtered = deck.checkSpellingAndTerms({
      slideId: slide1.getId(),
      includeNotes: false,
      ignoreWords: ['teh', 'presentaion'],
      customGlossary: { javascript: 'JavaScript' },
    });
    expect(filtered.issues.every((i) => i.slideId === slide1.getId())).toBe(true);
    expect(filtered.issues.some((i) => i.target === 'notes')).toBe(false);
    expect(filtered.byCode.SPELLING_TYPO).toBe(0);

    univer.dispose();
  });
});
