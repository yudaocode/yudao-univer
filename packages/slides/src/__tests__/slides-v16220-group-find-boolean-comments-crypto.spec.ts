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
import { describe, expect, it } from 'vitest';
import {
  FPageElement,
  FPresentation,
  FSlide,
  FSlideChart,
  FSlideDeck,
  FSlidePage,
  FSlideTable,
  FSlideTableCell,
} from '../facade';
import {
  AddSlideCommentCommand,
  AddSlideElementCommand,
  createDefaultSlideElement,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  DeleteSlideCommentCommand,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  decryptPptxBytes,
  encryptPptxBytes,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  FindAndReplaceSlideTextCommand,
  findAndReplaceSlideDeckText,
  findSlideDeckText,
  GroupSlideElementsCommand,
  importPptxBytes,
  inspectSlideDeckAccessibility,
  type ISlideChartElement,
  type ISlideGroupElement,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
  isEncryptedPptxBytes,
  MergeSlideShapesCommand,
  mergeSlideShapes,
  PptxEncryptionError,
  packZipSync,
  ReorderSlideReadingOrderCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  renderSlideChartToSvg,
  renderSlidePageToSvg,
  SLIDE_CHART_TYPES,
  type SlideShapeKind,
  type SlideTextWarpPreset,
  type SlideUnitModel,
  UngroupSlideElementsCommand,
  UniverSlidesPlugin,
  unpackZipSync,
  UpdateSlideElementsCommand,
} from '../index';

function createSlidesTestBed(initial?: Partial<ISlideUnitData>) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverSlidesPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const injector = univer.__getInjector();
  const instanceService = injector.get(IUniverInstanceService);
  const commandService = injector.get(ICommandService);
  const unit = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
    UniverInstanceType.UNIVER_SLIDE,
    initial ?? createDefaultSlideUnitData({ id: 'deck-v16220', name: 'Wave 1E Deck' })
  );
  return { univer, univerAPI, injector, commandService, unit };
}

describe('@yudaocode/univer-slides Wave 1E — Group/Ungroup, Find/Replace, Shape Boolean, WordArt Warp, Comments, A11y, Permissions, Crypto & 25 Charts', () => {
  it('groups & ungroups elements with proportional child scaling, FGroup Facade, SVG/PDF rendering, and <p:grpSp> .pptx round-trip', async () => {
    const { univer, univerAPI, commandService, unit } = createSlidesTestBed();
    const deck = univerAPI.getActiveSlideDeck()!;
    expect(univerAPI.getActivePresentation()?.getId()).toBe(deck.getId());
    const page = deck.getActiveSlide()!;
    const slideId = page.getId();

    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'shape',
      element: {
        id: 'box-a',
        name: 'Left Card',
        shapeType: 'roundRect',
        x: 100,
        y: 120,
        width: 160,
        height: 80,
        fillColor: '#2563eb',
        strokeColor: '#1d4ed8',
        strokeWidth: 2,
        text: 'Alpha Node',
      } as Partial<ISlideShapeElement>,
    });

    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'text',
      element: {
        id: 'txt-b',
        name: 'Right Label',
        x: 300,
        y: 140,
        width: 200,
        height: 60,
        fontSize: 20,
        text: 'Beta Metric',
      } as Partial<ISlideTextElement>,
    });

    // Group via Facade -> returns FGroup
    const fGroup = page.groupElements(['box-a', 'txt-b'], 'KPI Combo Group');
    expect(fGroup).not.toBeNull();
    const groupId = fGroup!.getId();
    const groupData = fGroup!.getData()!;
    expect(groupData.type).toBe('group');
    expect(groupData.x).toBe(100);
    expect(groupData.y).toBe(120);
    expect(groupData.width).toBe(400); // 500 - 100
    expect(groupData.height).toBe(80); // 200 - 120
    expect(groupData.children).toHaveLength(2);
    expect(groupData.children[0].x).toBe(0);
    expect(groupData.children[1].x).toBe(200);

    // Resize group 2x width and 1.5x height -> children scale proportionally
    expect(fGroup!.resize(800, 120)).toBe(true);
    expect(fGroup!.moveTo(50, 60)).toBe(true);
    const resizedGroup = page.getGroup(groupId)!.getData()!;
    expect(resizedGroup.width).toBe(800);
    expect(resizedGroup.height).toBe(120);
    expect(resizedGroup.children[0].width).toBe(320); // 160 * 2
    expect(resizedGroup.children[0].height).toBe(120); // 80 * 1.5
    expect(resizedGroup.children[1].x).toBe(400); // 200 * 2
    expect(resizedGroup.children[1].y).toBe(30); // 20 * 1.5

    // Render SVG & PDF recursively for group
    const svg = renderSlidePageToSvg(unit.getSlide(slideId)!, unit.save());
    expect(svg).toContain('data-element-type="group"');
    expect(svg).toContain('Alpha Node');
    expect(svg).toContain('Beta Metric');

    const pdfBytes = await exportSlidesToPdfBytes(unit.save());
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(1);

    // Export .pptx and verify OOXML <p:grpSp> + <p:grpSpPr> + <a:chOff> / <a:chExt>
    const pptxBytes = await exportPptxBytes(unit.save());
    const entries = unpackZipSync(pptxBytes);
    const slideXml = new TextDecoder().decode(entries.get('ppt/slides/slide1.xml')!);
    expect(slideXml).toContain('<p:grpSp>');
    expect(slideXml).toContain('<p:grpSpPr>');
    expect(slideXml).toContain('<a:chOff');
    expect(slideXml).toContain('<a:chExt');

    const reimported = await importPptxBytes(pptxBytes);
    const reSlide = reimported.slides[reimported.slideOrder[0]];
    const reGroup = Object.values(reSlide.elements).find(
      (e): e is ISlideGroupElement => e.type === 'group'
    );
    expect(reGroup).toBeDefined();
    expect(reGroup!.width).toBeCloseTo(800, 0);
    expect(reGroup!.height).toBeCloseTo(120, 0);
    expect(reGroup!.children).toHaveLength(2);

    // Ungroup restores children to transformed world coordinates
    expect(deck.ungroupElement(groupId, slideId)).toHaveLength(2);
    const afterUngroup = unit.getSlide(slideId)!;
    expect(afterUngroup.elements[groupId]).toBeUndefined();
    const restoredShape = afterUngroup.elements['box-a'];
    const restoredText = afterUngroup.elements['txt-b'];
    expect(restoredShape.x).toBe(50);
    expect(restoredShape.y).toBe(60);
    expect(restoredShape.width).toBe(320);
    expect(restoredShape.height).toBe(120);
    expect(restoredText.x).toBe(450); // 50 + 400
    expect(restoredText.y).toBe(90); // 60 + 30

    // Undo / Redo ungroup
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect(unit.getSlide(slideId)!.elements[groupId]?.type).toBe('group');
    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect(unit.getSlide(slideId)!.elements[groupId]).toBeUndefined();

    // Also test direct GroupSlideElementsCommand & UngroupSlideElementsCommand
    expect(
      commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementIds: ['box-a', 'txt-b'],
        groupId: 'grp-cmd-1',
      })
    ).toBe(true);
    expect(unit.getSlide(slideId)!.elements['grp-cmd-1']?.type).toBe('group');
    expect(
      commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        groupId: 'grp-cmd-1',
      })
    ).toBe(true);
    expect(unit.getSlide(slideId)!.elements['box-a']).toBeDefined();

    univer.dispose();
  });

  it('finds & replaces text across text boxes, shapes, table cells, SmartArt, codeBlocks, nested groups, and speaker notes', () => {
    const sample = createSampleExecutiveDeckData({ id: 'deck-find', name: 'Find Deck' });
    const { univer, univerAPI, commandService, unit } = createSlidesTestBed(sample);
    const deck = univerAPI.getActiveSlideDeck()!;
    expect(univerAPI.getActivePresentation()?.getId()).toBe(deck.getId());

    // Add a grouped element containing target keyword on cover slide
    const coverId = unit.save().slideOrder[0];
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId: coverId,
      elementType: 'shape',
      element: {
        id: 'grp-child-1',
        shapeType: 'rect',
        x: 40,
        y: 420,
        width: 140,
        height: 44,
        fillColor: '#1d4ed8',
        strokeColor: '#1e40af',
        strokeWidth: 1,
        text: '华东大区 Alpha 核心指标',
      } as Partial<ISlideShapeElement>,
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId: coverId,
      elementType: 'codeBlock',
      element: {
        id: 'grp-child-2',
        x: 200,
        y: 420,
        width: 220,
        height: 44,
        language: 'sql',
        code: "SELECT * FROM sales WHERE region = '华东大区' AND tier = 'Alpha';",
      },
    });
    commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
      unitId: unit.getUnitId(),
      slideId: coverId,
      elementIds: ['grp-child-1', 'grp-child-2'],
      groupId: 'grp-find-1',
    });

    const snap = unit.save();

    // 1. Search "华东大区" across elements (group children), tableCell, and speaker notes
    const matchesWithNotes = findSlideDeckText(snap, '华东大区', { includeNotes: true });
    const targetsHit = new Set(matchesWithNotes.map((m) => m.target));
    expect(targetsHit.has('element')).toBe(true); // inside group!
    expect(targetsHit.has('tableCell')).toBe(true); // on slide-table!
    expect(
      matchesWithNotes.some((m) => m.groupId === 'grp-find-1' && m.elementId === 'grp-child-1')
    ).toBe(true);

    // SmartArt match check
    const smartArtMatches = findSlideDeckText(snap, '数据底座汇聚');
    expect(smartArtMatches.some((m) => m.target === 'smartArt')).toBe(true);

    // Speaker notes toggle check ("重点解读" is in slide 2 speakerNotes)
    expect(findSlideDeckText(snap, '重点解读', { includeNotes: true }).some((m) => m.target === 'notes')).toBe(true);
    expect(findSlideDeckText(snap, '重点解读', { includeNotes: false })).toHaveLength(0);

    // Case sensitivity & wholeWord check on "Alpha"
    expect(findSlideDeckText(snap, 'alpha', { matchCase: true })).toHaveLength(0);
    expect(findSlideDeckText(snap, 'alpha', { matchCase: false }).length).toBeGreaterThanOrEqual(2);
    expect(findSlideDeckText(snap, 'Alph', { wholeWord: true })).toHaveLength(0);
    expect(findSlideDeckText(snap, 'Alpha', { wholeWord: true }).length).toBeGreaterThanOrEqual(2);

    // Replace via FindAndReplaceSlideTextCommand & Facade
    expect(
      commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
        unitId: unit.getUnitId(),
        findText: '华东大区',
        replaceText: '长三角战区',
        includeNotes: true,
      })
    ).toBe(true);

    expect(deck.findText('华东大区', { includeNotes: true })).toHaveLength(0);
    const replacedMatches = deck.findText('长三角战区', { includeNotes: true });
    expect(replacedMatches.length).toBeGreaterThanOrEqual(3);

    // Replace SmartArt text via Facade
    expect(deck.findAndReplace('数据底座汇聚', '全域指标汇聚')).toBe(1);
    expect(deck.findText('全域指标汇聚').some((m) => m.target === 'smartArt')).toBe(true);

    // Pure function check
    const pureRes = findAndReplaceSlideDeckText(unit.save(), 'Alpha', 'Omega', { wholeWord: true });
    expect(pureRes.replacedCount).toBe(2);
    expect(findSlideDeckText(pureRes.snapshot, 'Omega', { wholeWord: true })).toHaveLength(2); // 2 child elements inside grp-find-1

    univer.dispose();
  });

  it('executes clean-room shape boolean operations (union, intersect, subtract with holes, fragment) and WordArt textWarp round-trip', async () => {
    const shapeA = createDefaultSlideElement('shape', {
      id: 'sh-a',
      shapeType: 'rect',
      x: 100,
      y: 100,
      width: 200,
      height: 200,
      fillColor: '#2563eb',
      strokeColor: '#1e40af',
      strokeWidth: 2,
    }) as ISlideShapeElement;

    const shapeB = createDefaultSlideElement('shape', {
      id: 'sh-b',
      shapeType: 'rect',
      x: 200,
      y: 150,
      width: 200,
      height: 100,
      fillColor: '#10b981',
      strokeColor: '#047857',
      strokeWidth: 2,
    }) as ISlideShapeElement;

    // 1. Union: bounding box spans [100..400] x [100..300] => width 300, height 200
    const unionRes = mergeSlideShapes([shapeA, shapeB], 'union');
    expect(unionRes).toHaveLength(1);
    expect(unionRes[0].shapeType).toBe('custom');
    expect(unionRes[0].x).toBeCloseTo(100, 1);
    expect(unionRes[0].y).toBeCloseTo(100, 1);
    expect(unionRes[0].width).toBeCloseTo(300, 1);
    expect(unionRes[0].height).toBeCloseTo(200, 1);
    expect(unionRes[0].customPath).toContain('M ');

    // 2. Intersect: overlap is [200..300] x [150..250] => width 100, height 100
    const intersectRes = mergeSlideShapes([shapeA, shapeB], 'intersect');
    expect(intersectRes).toHaveLength(1);
    expect(intersectRes[0].x).toBeCloseTo(200, 1);
    expect(intersectRes[0].y).toBeCloseTo(150, 1);
    expect(intersectRes[0].width).toBeCloseTo(100, 1);
    expect(intersectRes[0].height).toBeCloseTo(100, 1);

    // 3. Subtract: inner hole cutout when smaller ellipse/diamond is fully inside outer rect
    const innerHole = createDefaultSlideElement('shape', {
      id: 'sh-hole',
      shapeType: 'diamond',
      x: 150,
      y: 150,
      width: 100,
      height: 100,
    }) as ISlideShapeElement;
    const subtractHoleRes = mergeSlideShapes([shapeA, innerHole], 'subtract');
    expect(subtractHoleRes).toHaveLength(1);
    expect(subtractHoleRes[0].customPolygons?.length).toBe(2); // outer boundary + inner hole ring!

    // 4. Fragment: two overlapping rectangles split into 3 disjoint regions (A\B, A∩B, B\A)
    const fragmentRes = mergeSlideShapes([shapeA, shapeB], 'fragment');
    expect(fragmentRes).toHaveLength(3);

    // Also verify preset polygon conversion across diverse shapes
    const presetKinds: SlideShapeKind[] = [
      'roundRect',
      'ellipse',
      'triangle',
      'pentagon',
      'hexagon',
      'star',
      'arrowRight',
    ];
    for (const kind of presetKinds) {
      const s1 = createDefaultSlideElement('shape', {
        shapeType: kind,
        x: 80,
        y: 80,
        width: 160,
        height: 140,
      });
      const s2 = createDefaultSlideElement('shape', {
        shapeType: 'ellipse',
        x: 140,
        y: 100,
        width: 160,
        height: 140,
      });
      const merged = mergeSlideShapes([s1, s2], 'union');
      expect(merged.length).toBeGreaterThanOrEqual(1);
    }

    // 5. MergeSlideShapesCommand + WordArt textWarp presets SVG & <a:prstTxWarp> .pptx round-trip
    const { univer, univerAPI, commandService, unit } = createSlidesTestBed();
    const page = univerAPI.getActivePresentation()!.getActiveSlide()!;
    const slideId = page.getId();

    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'shape',
      element: shapeA,
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'shape',
      element: shapeB,
    });
    expect(
      commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementIds: ['sh-a', 'sh-b'],
        mode: 'subtract',
      })
    ).toBe(true);

    const warpPresets: SlideTextWarpPreset[] = ['archUp', 'archDown', 'wave', 'inflate', 'slantUp'];
    warpPresets.forEach((preset, idx) => {
      commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementType: 'text',
        element: {
          id: `warp-txt-${preset}`,
          x: 60,
          y: 40 + idx * 70,
          width: 320,
          height: 60,
          text: `Curved WordArt ${preset}`,
          textWarp: preset,
          wordArt: {
            enabled: true,
            gradientFrom: '#2563eb',
            gradientTo: '#ec4899',
          },
        } as Partial<ISlideTextElement>,
      });
    });

    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'shape',
      element: {
        id: 'warp-shape-wave',
        shapeType: 'roundRect',
        x: 450,
        y: 80,
        width: 260,
        height: 90,
        fillColor: '#0f172a',
        strokeColor: '#38bdf8',
        strokeWidth: 2,
        text: 'Warped Banner Shape',
        textWarp: 'wave',
      } as Partial<ISlideShapeElement>,
    });

    const svg = renderSlidePageToSvg(unit.getSlide(slideId)!, unit.save());
    expect(svg).toContain('<textPath');
    expect(svg).toContain('Curved WordArt archUp');
    expect(svg).toContain('Warped Banner Shape');

    const pptxBytes = await exportPptxBytes(unit.save());
    const entries = unpackZipSync(pptxBytes);
    const slideXml = new TextDecoder().decode(entries.get('ppt/slides/slide1.xml')!);
    expect(slideXml).toContain('<a:prstTxWarp prst="textArchUp"');
    expect(slideXml).toContain('<a:prstTxWarp prst="textArchDown"');
    expect(slideXml).toContain('<a:prstTxWarp prst="textWave1"');
    expect(slideXml).toContain('<a:prstTxWarp prst="textInflate"');
    expect(slideXml).toContain('<a:prstTxWarp prst="textSlantUp"');
    expect(slideXml).toContain('<a:custGeom>');

    const reimported = await importPptxBytes(pptxBytes);
    const reSlide = reimported.slides[reimported.slideOrder[0]];
    for (const preset of warpPresets) {
      const found = Object.values(reSlide.elements).find(
        (e): e is ISlideTextElement => e.type === 'text' && e.text.includes(`Curved WordArt ${preset}`)
      );
      expect(found?.textWarp).toBe(preset);
    }
    const reShapeWarp = Object.values(reSlide.elements).find(
      (e): e is ISlideShapeElement => e.type === 'shape' && e.text === 'Warped Banner Shape'
    );
    expect(reShapeWarp?.textWarp).toBe('wave');

    univer.dispose();
  });

  it('manages thread comments, accessibility altText (<p:cNvPr descr>) & reading order, and enforces FPresentationPermission & FSlideObjectPermission', async () => {
    const { univer, univerAPI, commandService, unit } = createSlidesTestBed();
    const deck = univerAPI.getActiveSlideDeck()!;
    expect(univerAPI.getActivePresentation()?.getId()).toBe(deck.getId());
    const page = deck.getActiveSlide()!;
    const slideId = page.getId();

    // 1. Add image without altText -> accessibility inspector flags MISSING_ALT_TEXT
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'image',
      element: {
        id: 'img-hero',
        name: 'Product Architecture Diagram',
        src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
        x: 120,
        y: 120,
        width: 320,
        height: 200,
      },
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'shape',
      element: {
        id: 'deco-bg',
        name: 'Decorative Accent',
        shapeType: 'ellipse',
        x: 500,
        y: 120,
        width: 80,
        height: 80,
        fillColor: '#e2e8f0',
        strokeColor: 'none',
        strokeWidth: 0,
      } as Partial<ISlideShapeElement>,
    });

    const initialA11y = inspectSlideDeckAccessibility(unit);
    expect(initialA11y.passed).toBe(false);
    expect(initialA11y.issues.some((i) => i.elementId === 'img-hero' && i.code === 'MISSING_ALT_TEXT')).toBe(true);

    // Fix accessibility by providing altText on image and isDecorative on decorative shape
    commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      updates: [
        { id: 'img-hero', patch: { altText: '系统分层架构全景图' } },
        { id: 'deco-bg', patch: { isDecorative: true } },
      ],
    });

    const fixedA11y = deck.inspectAccessibility();
    expect(fixedA11y.passed).toBe(true);

    // Reorder reading order via command & Facade
    expect(
      commandService.syncExecuteCommand(ReorderSlideReadingOrderCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementId: 'img-hero',
        toIndex: 0,
      })
    ).toBe(true);
    expect(page.getReadingOrder()[0]).toBe('img-hero');

    // 2. Slide & Element-Anchored Thread Comments lifecycle
    const createdCmt = page.addComment({
      id: 'cmt-1',
      elementId: 'img-hero',
      author: '林总监',
      text: '请在此架构图中补充数据安全网关层',
      x: 420,
      y: 110,
    });
    expect(createdCmt?.id).toBe('cmt-1');
    expect(
      commandService.syncExecuteCommand(ReplySlideCommentCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        commentId: 'cmt-1',
        author: '张架构师',
        text: '已收到，将在下一版本补充网关节点',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(ResolveSlideCommentCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        commentId: 'cmt-1',
        resolved: true,
      })
    ).toBe(true);

    expect(page.getComments()).toHaveLength(1);
    expect(page.getComments()[0].replies).toHaveLength(1);
    expect(page.getComments()[0].resolved).toBe(true);

    // Verify <p:cNvPr descr="..."> + decorative + comments round-trip in .pptx
    const pptxBytes = await exportPptxBytes(unit.save());
    const entries = unpackZipSync(pptxBytes);
    const slideXml = new TextDecoder().decode(entries.get('ppt/slides/slide1.xml')!);
    expect(slideXml).toContain('descr="系统分层架构全景图"');
    expect(slideXml).toContain('<adec:decorative ');
    expect(slideXml).toContain('val="1"/>');

    const reimported = await importPptxBytes(pptxBytes);
    const reSlide = reimported.slides[reimported.slideOrder[0]];
    const reImg = Object.values(reSlide.elements).find((e) => e.type === 'image');
    const reDeco = Object.values(reSlide.elements).find((e) => e.name === 'Decorative Accent');
    expect(reImg?.altText).toBe('系统分层架构全景图');
    expect(reDeco?.isDecorative).toBe(true);
    expect(reSlide.comments).toHaveLength(1);
    expect(reSlide.comments![0].replies[0].text).toContain('补充网关节点');

    // Delete comment
    expect(
      commandService.syncExecuteCommand(DeleteSlideCommentCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        commentId: 'cmt-1',
      })
    ).toBe(true);
    expect(page.getComments()).toHaveLength(0);

    // 3. Permissions enforcement (FPresentationPermission & FSlideObjectPermission)
    const objPerm = page.getObjectPermission('img-hero');
    expect(objPerm.canEdit()).toBe(true);
    expect(objPerm.lock()).toBe(true);
    expect(objPerm.isLocked()).toBe(true);
    expect(objPerm.canEdit()).toBe(false);

    // Locked element rejects update & delete
    expect(
      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        updates: [{ id: 'img-hero', patch: { x: 999 } }],
      })
    ).toBe(false);
    expect(unit.getSlide(slideId)!.elements['img-hero'].x).toBe(120);
    expect(
      commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementIds: ['img-hero'],
      })
    ).toBe(false);

    expect(objPerm.unlock()).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        updates: [{ id: 'img-hero', patch: { x: 180 } }],
      })
    ).toBe(true);
    expect(unit.getSlide(slideId)!.elements['img-hero'].x).toBe(180);

    // Presentation-level readOnly & protectedSlideIds & allowedEditors
    const deckPerm = deck.getPermission();
    const secondPage = deck.appendSlide('blank', 'Second Slide')!;
    expect(deckPerm.protectSlide(secondPage.getId())).toBe(true);
    expect(deckPerm.isSlideProtected(secondPage.getId())).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteSlidePageCommand.id, {
        unitId: unit.getUnitId(),
        slideId: secondPage.getId(),
      })
    ).toBe(false);
    expect(deckPerm.unprotectSlide(secondPage.getId())).toBe(true);

    expect(deckPerm.setReadOnly(true)).toBe(true);
    expect(deckPerm.canEdit()).toBe(false);
    expect(
      commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementType: 'text',
      })
    ).toBe(false);

    expect(deckPerm.setReadOnly(false)).toBe(true);
    expect(deckPerm.setAllowedEditors(['alice', 'bob'], 'charlie')).toBe(true);
    expect(deckPerm.canEdit()).toBe(false);
    expect(deckPerm.canEdit('alice')).toBe(true);
    expect(deckPerm.setAllowedEditors(['alice', 'bob'], 'alice')).toBe(true);
    expect(deckPerm.canEdit()).toBe(true);

    univer.dispose();
  });

  it('encrypts & decrypts .pptx via pure-TS MS-OFFCRYPTO Agile AES-256 OLE2 container with password validation', async () => {
    const sample = createSampleExecutiveDeckData({ id: 'crypto-deck', name: 'Encrypted Presentation' });
    const plainPptx = await exportPptxBytes(sample);
    expect(isEncryptedPptxBytes(plainPptx)).toBe(false);

    // Low-level encryptPptxBytes / decryptPptxBytes
    const rawEncrypted = encryptPptxBytes(plainPptx, 'Univer#2026!Secret', { spinCount: 2048 });
    expect(isEncryptedPptxBytes(rawEncrypted)).toBe(true);
    // Verify OLE2 CFB magic signature D0 CF 11 E0 A1 B1 1A E1
    expect(Array.from(rawEncrypted.slice(0, 8))).toEqual([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

    const rawDecrypted = decryptPptxBytes(rawEncrypted, 'Univer#2026!Secret');
    expect(rawDecrypted).toEqual(plainPptx);

    // High-level exportPptxBytes({ password }) & importPptxBytes(bytes, { password })
    const encryptedDeckBytes = await exportPptxBytes(sample, { password: 'DeckPassword99' });
    expect(isEncryptedPptxBytes(encryptedDeckBytes)).toBe(true);

    // Missing password -> PPTX_PASSWORD_REQUIRED
    await expect(importPptxBytes(encryptedDeckBytes)).rejects.toMatchObject({
      name: 'PptxEncryptionError',
      code: 'PPTX_PASSWORD_REQUIRED',
    });

    // Wrong password -> PPTX_INVALID_PASSWORD
    try {
      await importPptxBytes(encryptedDeckBytes, { password: 'WrongPassword!' });
      expect.unreachable('Should reject invalid password');
    } catch (err) {
      expect(err).toBeInstanceOf(PptxEncryptionError);
      expect((err as PptxEncryptionError).code).toBe('PPTX_INVALID_PASSWORD');
    }

    // Correct password -> full lossless round-trip
    const restored = await importPptxBytes(encryptedDeckBytes, { password: 'DeckPassword99' });
    expect(restored.slideOrder).toHaveLength(sample.slideOrder.length);
    expect(restored.slides[restored.slideOrder[0]].title).toBe(
      sample.slides[sample.slideOrder[0]].title
    );
  });

  it('renders all 25 extended chart types to vector SVG and preserves chartType across .pptx round-trip', async () => {
    expect(SLIDE_CHART_TYPES).toHaveLength(25);
    const { univer, commandService, unit } = createSlidesTestBed();
    const slideId = unit.getActiveSlideId();

    for (let i = 0; i < SLIDE_CHART_TYPES.length; i++) {
      const chartType = SLIDE_CHART_TYPES[i];
      const chartEl: ISlideChartElement = {
        id: `chart-${chartType}`,
        type: 'chart',
        name: `Chart ${chartType}`,
        chartType,
        title: `Metric ${chartType}`,
        x: 40 + (i % 4) * 220,
        y: 30 + Math.floor(i / 4) * 75,
        width: 200,
        height: 140,
        categories: ['Q1', 'Q2', 'Q3', 'Q4'],
        series: [
          { name: 'Series A', values: [120, 165, 142, 210] },
          { name: 'Series B', values: [85, 110, 138, 175] },
        ],
        showLegend: true,
      };

      const svg = renderSlideChartToSvg(chartEl, unit.getTheme());
      expect(svg).toContain('<svg');
      expect(svg).toContain(`data-chart-type="${chartType}"`);
      expect(/<(rect|path|circle|polygon|line|polyline)\b/.test(svg)).toBe(true);

      commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: unit.getUnitId(),
        slideId,
        elementType: 'chart',
        element: chartEl,
      });
    }

    // Verify .pptx round-trip preserves all 25 chart types (including external native OOXML <p:grpSp> import check)
    const pptxBytes = await exportPptxBytes(unit.save());
    const reimported = await importPptxBytes(pptxBytes);
    const reSlide = reimported.slides[reimported.slideOrder[0]];
    const importedTypes = new Set(
      Object.values(reSlide.elements)
        .filter((e): e is ISlideChartElement => e.type === 'chart')
        .map((e) => e.chartType)
    );
    for (const ct of SLIDE_CHART_TYPES) {
      expect(importedTypes.has(ct), `Expected chartType ${ct} after .pptx round-trip`).toBe(true);
    }

    // Also verify importing a pure native PowerPoint <p:grpSp> without Univer custom metadata
    const nativeGroupPptx = plainMinimalGroupPptx(pptxBytes);
    const nativeGroupDeck = await importPptxBytes(nativeGroupPptx);
    const firstSlide = nativeGroupDeck.slides[nativeGroupDeck.slideOrder[0]];
    const importedNativeGroup = Object.values(firstSlide.elements).find((e) => e.type === 'group') as
      | ISlideGroupElement
      | undefined;
    expect(importedNativeGroup).toBeDefined();
    expect(importedNativeGroup!.altText).toBe('Native PowerPoint Group Alt');

    univer.dispose();
  });

  it('exposes Univer Pro OO Facade hierarchy (FPresentation, FSlide, FPageElement, FSlideChart, FSlideTable & FSlideTableCell)', () => {
    const { univer, univerAPI } = createSlidesTestBed();

    // 1. FPresentation & FSlide aliases
    expect(FPresentation).toBe(FSlideDeck);
    expect(FSlide).toBe(FSlidePage);

    const presentation = univerAPI.getActivePresentation()!;
    expect(presentation).toBeInstanceOf(FPresentation);
    const slide = presentation.getActiveSlide()!;
    expect(slide).toBeInstanceOf(FSlide);

    // 2. Add shape, chart, and table elements & inspect via getPageElements / getPageElementById
    const addedShape = slide.addElement('shape', {
      id: 'el-facade-shape',
      x: 80,
      y: 90,
      width: 180,
      height: 70,
      text: 'Facade Shape',
    });
    expect(addedShape?.id).toBe('el-facade-shape');

    const addedChart = slide.addElement('chart', {
      id: 'el-facade-chart',
      x: 300,
      y: 90,
      width: 360,
      height: 220,
    });
    expect(addedChart?.id).toBe('el-facade-chart');

    const addedTable = slide.addElement('table', {
      id: 'el-facade-table',
      x: 80,
      y: 330,
      width: 480,
      height: 160,
      rows: 3,
      cols: 3,
    });
    expect(addedTable?.id).toBe('el-facade-table');

    const pageElements = slide.getPageElements();
    expect(pageElements.length).toBeGreaterThanOrEqual(3);
    expect(pageElements.every((el) => el instanceof FPageElement)).toBe(true);

    const fShape = slide.getPageElementById('el-facade-shape')!;
    expect(fShape).toBeInstanceOf(FPageElement);
    expect(fShape.getId()).toBe('el-facade-shape');
    expect(fShape.getType()).toBe('shape');
    expect(fShape.getBounds()).toEqual({ x: 80, y: 90, width: 180, height: 70 });
    expect(fShape.setBounds({ x: 100, y: 110, width: 210, height: 85 })).toBe(true);
    expect(fShape.getBounds()).toEqual({ x: 100, y: 110, width: 210, height: 85 });
    expect(fShape.setRotation(15)).toBe(true);
    expect(fShape.getRotation()).toBe(15);
    expect(fShape.setAltText('核心模块说明框', false)).toBe(true);
    expect(fShape.getAltText()).toBe('核心模块说明框');

    // 3. FSlideChart (extends FPageElement)
    const fChart = slide.getChartById('el-facade-chart')!;
    expect(fChart).toBeInstanceOf(FSlideChart);
    expect(fChart).toBeInstanceOf(FPageElement);
    expect(slide.getChartById('el-facade-shape')).toBeNull();
    expect(fChart.getChartType()).toBe('column');
    expect(fChart.setChartType('line')).toBe(true);
    expect(fChart.getChartType()).toBe('line');
    expect(fChart.setTitle('年度营收趋势')).toBe(true);
    expect(fChart.getTitle()).toBe('年度营收趋势');
    expect(
      fChart.setSeries(
        ['H1', 'H2'],
        [
          { name: '华东', values: [320, 480] },
          { name: '华南', values: [260, 390] },
        ]
      )
    ).toBe(true);
    expect(fChart.getCategories()).toEqual(['H1', 'H2']);
    expect(fChart.getSeries()).toHaveLength(2);
    expect(fChart.getSeries()[0].values).toEqual([320, 480]);

    // 4. FSlideTable & FSlideTableCell (extends FPageElement)
    const fTable = slide.getTableById('el-facade-table')!;
    expect(fTable).toBeInstanceOf(FSlideTable);
    expect(fTable).toBeInstanceOf(FPageElement);
    expect(slide.getTableById('el-facade-chart')).toBeNull();
    expect(fTable.getRowCount()).toBe(3);
    expect(fTable.getColumnCount()).toBe(3);

    const cell12 = fTable.getCell(1, 2);
    expect(cell12).toBeInstanceOf(FSlideTableCell);
    expect(cell12.getRow()).toBe(1);
    expect(cell12.getColumn()).toBe(2);
    expect(cell12.setText('¥1,280万')).toBe(true);
    expect(cell12.getText()).toBe('¥1,280万');

    expect(fTable.setCellText(2, 0, '合计指标')).toBe(true);
    expect(fTable.getCell(2, 0).getText()).toBe('合计指标');
    expect(fTable.setCellText(9, 9, '越界')).toBe(false);

    // 5. FPageElement.remove()
    expect(fShape.remove()).toBe(true);
    expect(slide.getPageElementById('el-facade-shape')).toBeNull();

    univer.dispose();
  });
});

function plainMinimalGroupPptx(templatePptx: Uint8Array): Uint8Array {
  const entries = unpackZipSync(templatePptx);
  entries.set(
    'ppt/slides/slide1.xml',
    new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="Native Group Slide">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/><a:chOff x="0" y="0"/><a:chExt cx="12192000" cy="6858000"/></a:xfrm></p:grpSpPr>
      <p:grpSp>
        <p:nvGrpSpPr>
          <p:cNvPr id="10" name="Native Group" descr="Native PowerPoint Group Alt"/>
          <p:cNvGrpSpPr/>
          <p:nvPr/>
        </p:nvGrpSpPr>
        <p:grpSpPr>
          <a:xfrm>
            <a:off x="1270000" y="1270000"/>
            <a:ext cx="2540000" cy="1270000"/>
            <a:chOff x="0" y="0"/>
            <a:chExt cx="1270000" cy="1270000"/>
          </a:xfrm>
        </p:grpSpPr>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="11" name="Inner Box" descr="Inner Alt"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="1270000"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
          <p:txBody><a:bodyPr><a:prstTxWarp prst="textArchUp"/></a:bodyPr><a:lstStyle/><a:p><a:r><a:t>Grouped Hello</a:t></a:r></a:p></p:txBody>
        </p:sp>
      </p:grpSp>
    </p:spTree>
  </p:cSld>
</p:sld>`)
  );
  return packZipSync(
    Array.from(entries.entries()).map(([name, content]) => ({ name, content }))
  );
}
