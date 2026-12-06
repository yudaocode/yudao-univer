import {
  ICommandService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  ApplyBoardSnapshotMutation,
  AssignBoardBreakoutFrameCommand,
  BOARD_CHART_TYPES,
  BOARD_RESOURCE_STENCIL_PACKS,
  BOARD_SCENE_TEMPLATES,
  type BoardChartType,
  containsInlineLatexMath,
  createBoardFromTemplate,
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  exportBoardPrintHtml,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToSvg,
  formatBoardResourceUri,
  getBoardResourceItem,
  type IBoardFrameElement,
  IBoardSelectionService,
  instantiateBoardElementFromResource,
  parseBoardResourceUri,
  renderBoardLatexDataUri,
  renderBoardLatexSvg,
  renderTextWithInlineLatexSvg,
  searchBoardResourceStencils,
  UniverBoardsPlugin,
} from '../index';
import {
  FBoardChart,
  FBoardElementPermission,
  FBoardMindMap,
  FBoardMindMapNode,
  FBoardPermission,
  FBoardTable,
} from '../facade';

function rectsOverlap(
  a: { x: number; y: number; width: number; height: number },
  b: { x: number; y: number; width: number; height: number }
): boolean {
  return (
    a.x < b.x + b.width &&
    a.x + a.width > b.x &&
    a.y < b.y + b.height &&
    a.y + a.height > b.y
  );
}

describe('@yudaocode/univer-boards v1.6.220 LaTeX vector engine, static resource stencils, print HTML, laser, breakout, 16 charts & Pro facades', () => {
  it('renders standalone LaTeX formulas and inline $...$ / $$...$$ math to vector SVG and exports cleanly across SVG, PDF & PPTX', async () => {
    const complexFormula =
      '\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a} + \\sqrt[3]{x_{i}} + \\sum_{k=1}^{n} \\alpha_{k} \\cdot \\Omega \\leq \\infty';
    const svg = renderBoardLatexSvg(complexFormula, {
      displayMode: true,
      fontSize: 20,
      color: '#1E293B',
    });

    expect(svg.startsWith('<svg ')).toBe(true);
    expect(svg).toContain('board-latex-frac');
    expect(svg).toContain('board-latex-frac-bar');
    expect(svg).toContain('board-latex-sqrt');
    expect(svg).toContain('board-latex-limits');
    expect(svg).toContain('\u00B1'); // \pm
    expect(svg).toContain('\u2211'); // \sum
    expect(svg).toContain('\u03B1'); // \alpha
    expect(svg).toContain('\u03A9'); // \Omega
    expect(svg).toContain('\u2264'); // \leq
    expect(svg).toContain('\u221E'); // \infty

    // Operators, integrals, products, limits, arrows, text & matrices
    const matrixAndCalc =
      '\\lim_{x \\to 0} \\int_{a}^{b} \\prod_{j=1}^{m} \\Delta x \\Rightarrow \\begin{bmatrix} 1 & \\omega \\\\ \\Sigma & \\approx 0 \\end{bmatrix} + \\begin{pmatrix} p & q \\\\ r & s \\end{pmatrix} + \\text{SLA}';
    const matrixSvg = renderBoardLatexSvg(matrixAndCalc);
    expect(matrixSvg).toContain('data-matrix-kind="bmatrix"');
    expect(matrixSvg).toContain('data-matrix-kind="pmatrix"');
    expect(matrixSvg).toContain('\u222B'); // \int
    expect(matrixSvg).toContain('\u220F'); // \prod
    expect(matrixSvg).toContain('\u0394'); // \Delta
    expect(matrixSvg).toContain('\u21D2'); // \Rightarrow
    expect(matrixSvg).toContain('\u03C9'); // \omega
    expect(matrixSvg).toContain('\u2248'); // \approx
    expect(matrixSvg).toContain('SLA');

    const dataUri = renderBoardLatexDataUri('\\frac{1}{\\sqrt{2\\pi}}');
    expect(dataUri.startsWith('data:image/svg+xml;utf8,')).toBe(true);

    // Inline math detection & rendering
    expect(containsInlineLatexMath('Plain text without math')).toBe(false);
    expect(containsInlineLatexMath('Complexity $O(n^{2})$ and $\\frac{a}{b}$')).toBe(true);
    expect(containsInlineLatexMath('Display $$\\sum_{i=1}^{n} x_{i}$$ block')).toBe(true);

    const inlineSvg = renderTextWithInlineLatexSvg(
      'Latency $T = \\frac{Q}{\\mu - \\lambda}$ ms'
    );
    expect(inlineSvg.startsWith('<svg ')).toBe(true);
    expect(inlineSvg).toContain('board-inline-math');
    expect(inlineSvg).toContain('board-latex-frac-bar');

    // Full board SVG, PDF & PPTX export with 'latex' element and inline $...$ sticky/shape/text
    const latexEl = createDefaultBoardElement('latex', {
      id: 'latex-1',
      latex: '\\frac{\\alpha + \\beta}{\\sqrt{\\gamma}}',
      x: 120,
      y: 120,
    });
    const stickyMath = createDefaultBoardElement('sticky', {
      id: 'sticky-math',
      text: '吞吐公式 $R = N \\times \\mu$',
      x: 420,
      y: 120,
    });
    const shapeMath = createDefaultBoardElement('shape', {
      id: 'shape-math',
      text: '阈值 $p \\neq 0$',
      x: 120,
      y: 260,
    });
    const textMath = createDefaultBoardElement('text', {
      id: 'text-math',
      text: '误差上界 $$\\epsilon \\div 2$$',
      x: 420,
      y: 260,
    });

    const snap = createDefaultBoardUnitData({
      name: 'Math Export Board',
      elements: {
        [latexEl.id]: latexEl,
        [stickyMath.id]: stickyMath,
        [shapeMath.id]: shapeMath,
        [textMath.id]: textMath,
      },
      elementOrder: [latexEl.id, stickyMath.id, shapeMath.id, textMath.id],
    });

    const boardSvg = exportBoardToSvg(snap);
    expect(boardSvg).toContain('data-element-type="latex"');
    expect(boardSvg).toContain('board-inline-latex-block');

    const pdfBytes = await exportBoardToPdfBytes(snap);
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(1);

    const pptxBytes = exportBoardToPptxBytes(snap, { mode: 'single' });
    const pptxStr = new TextDecoder('utf-8', { fatal: false }).decode(pptxBytes);
    expect(pptxStr).toContain('LaTeX latex-1');
    expect(pptxStr).toContain('sqrt');
  });

  it('parses, formats, searches, and instantiates all 4 Static Resource Stencil packs and all 5 Multi-Frame Scene Templates', () => {
    expect(BOARD_RESOURCE_STENCIL_PACKS.map((p) => p.id)).toEqual([
      'cloud-arch',
      'flowchart-bpmn',
      'ui-wireframe',
      'status-badges',
    ]);

    expect(parseBoardResourceUri('#resource=cloud-arch/api-gateway')).toEqual({
      packId: 'cloud-arch',
      itemId: 'api-gateway',
    });
    expect(parseBoardResourceUri('invalid-uri')).toBeNull();
    expect(formatBoardResourceUri('flowchart-bpmn', 'exclusive-gateway')).toBe(
      '#resource=flowchart-bpmn/exclusive-gateway'
    );

    // Every item in every pack must round-trip URI, contain crisp multi-element <svg>, and instantiate cleanly
    let totalItems = 0;
    for (const pack of BOARD_RESOURCE_STENCIL_PACKS) {
      expect(pack.items.length).toBeGreaterThanOrEqual(6);
      for (const item of pack.items) {
        totalItems += 1;
        expect(item.svg.startsWith('<svg ')).toBe(true);
        expect(getBoardResourceItem(item.uri)?.id).toBe(item.id);
        expect(getBoardResourceItem(pack.id, item.id)?.uri).toBe(item.uri);

        const el = instantiateBoardElementFromResource(item.uri, { x: 200, y: 240 });
        expect(el.type).toBe('image');
        expect(el.resourceUri).toBe(item.uri);
        expect(el.src.startsWith('data:image/svg+xml;utf8,')).toBe(true);
        expect(el.x).toBe(200);
        expect(el.y).toBe(240);
      }
    }
    expect(totalItems).toBe(27);

    // Search & pack filtering
    expect(searchBoardResourceStencils('Gateway').length).toBeGreaterThanOrEqual(2);
    expect(searchBoardResourceStencils('', 'status-badges')).toHaveLength(6);

    // 5 Whole-Board Scene Templates
    const expectedIds = [
      'system-architecture',
      'sprint-retro',
      'user-story-map',
      'business-model-canvas',
      'incident-fishbone',
    ];
    expect(BOARD_SCENE_TEMPLATES.map((t) => t.id)).toEqual(expectedIds);

    for (const tplId of expectedIds) {
      const boardSnap = createBoardFromTemplate(tplId);
      expect(boardSnap.frameOrder.length).toBeGreaterThanOrEqual(2);
      const frames = boardSnap.frameOrder.map(
        (fid) => boardSnap.elements[fid] as IBoardFrameElement
      );
      for (let i = 0; i < frames.length; i += 1) {
        for (let j = i + 1; j < frames.length; j += 1) {
          expect(rectsOverlap(frames[i], frames[j])).toBe(false);
        }
      }
      const svg = exportBoardToSvg(boardSnap);
      expect(svg.startsWith('<svg ')).toBe(true);
    }
  });

  it('supports exportBoardPrintHtml, ephemeral Laser pointer strokes with TTL pruning, Breakout frame assignment, and all 16 chart types', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const board = univerAPI.createBoard(createBoardFromTemplate('sprint-retro'));
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const selectionService = injector.get(IBoardSelectionService);

    // 1. Print HTML export: frame-per-page, whole-board, and selection modes
    const framesHtml = exportBoardPrintHtml(board.save(), {
      scope: 'frames',
      orientation: 'landscape',
      dpiScale: 3,
      background: 'white',
    });
    expect(framesHtml).toContain('<!DOCTYPE html>');
    expect(framesHtml).toContain('data-scope="frames"');
    expect(framesHtml).toContain('data-dpi-scale="3"');
    expect(framesHtml).toContain('data-page-count="3"');
    expect(framesHtml).toContain('288 DPI (3x)');
    expect(framesHtml).toContain('@page { size: A4 landscape; margin: 10mm; }');

    const wholeHtml = board.exportPrintHtml({
      scope: 'board',
      orientation: 'portrait',
      dpiScale: 4,
      background: 'transparent',
    });
    expect(wholeHtml).toContain('data-scope="board"');
    expect(wholeHtml).toContain('data-orientation="portrait"');
    expect(wholeHtml).toContain('data-dpi-scale="4"');
    expect(wholeHtml).toContain('data-page-count="1"');

    // 2. Laser pointer ephemeral ink trail on BoardSelectionService
    selectionService.setActiveTool('laser');
    expect(selectionService.getActiveTool()).toBe('laser');

    const s1 = selectionService.pushLaserPoint(
      { x: 120, y: 160 },
      { authorId: 'user-host', color: '#EF4444', now: 1000 }
    );
    expect(s1.ttlMs).toBe(1800);
    const s1Updated = selectionService.pushLaserPoint(180, 210, {
      authorId: 'user-host',
      color: '#EF4444',
      now: 1200,
    });
    expect(s1Updated.id).toBe(s1.id);
    expect(s1Updated.points).toHaveLength(2);

    expect(selectionService.getActiveLaserStrokes(2500)).toHaveLength(1);
    expect(selectionService.pruneExpiredLaserStrokes(2900)).toHaveLength(0);
    expect(selectionService.getActiveLaserStrokes(2900)).toHaveLength(0);

    // 3. Breakout Room Frame Assignment + Undo/Redo + SVG badge
    expect(
      commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
        frameId: 'retro-frame-good',
        breakoutGroup: {
          groupName: '第 1 敏捷小组',
          assigneeNames: ['林工', '陈工'],
          durationSeconds: 600,
          lockedToAssignees: true,
        },
      })
    ).toBe(true);

    const updatedFrame = board.getElementById('retro-frame-good') as IBoardFrameElement;
    expect(updatedFrame.breakoutGroup).toEqual({
      groupName: '第 1 敏捷小组',
      assigneeNames: ['林工', '陈工'],
      durationSeconds: 600,
      lockedToAssignees: true,
    });
    expect(board.exportSvg({ frameId: 'retro-frame-good' })).toContain('第 1 敏捷小组 (2)');

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect((board.getElementById('retro-frame-good') as IBoardFrameElement).breakoutGroup).toBeUndefined();
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect((board.getElementById('retro-frame-good') as IBoardFrameElement).breakoutGroup?.groupName).toBe(
      '第 1 敏捷小组'
    );

    // 4. Extended 16 BoardChartType variants render distinct SVG primitives cleanly
    const requiredChartTypes: BoardChartType[] = [
      'bar',
      'column',
      'stackedBar',
      'line',
      'area',
      'pie',
      'doughnut',
      'radar',
      'scatter',
      'bubble',
      'funnel',
      'waterfall',
      'treemap',
      'gauge',
      'heatmap',
      'sankey',
    ];
    expect(BOARD_CHART_TYPES).toEqual(requiredChartTypes);

    const chartElements = Object.fromEntries(
      requiredChartTypes.map((ct, idx) => {
        const el = createDefaultBoardElement('chart', {
          id: `chart-${ct}`,
          chartType: ct,
          title: `Chart ${ct}`,
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: 'S1', values: [48, 36, -12, 28] },
            { name: 'S2', values: [30, 44, 22, 35] },
          ],
          x: (idx % 4) * 340,
          y: Math.floor(idx / 4) * 240,
        });
        return [el.id, el];
      })
    );

    const allChartsSnap = createDefaultBoardUnitData({
      elements: chartElements,
      elementOrder: Object.keys(chartElements),
    });
    const chartsSvg = exportBoardToSvg(allChartsSnap);
    expect(chartsSvg).toContain('chart-doughnut-arc');
    expect(chartsSvg).toContain('chart-area-fill');
    expect(chartsSvg).toContain('chart-scatter-pt');
    expect(chartsSvg).toContain('chart-funnel-stage');
    expect(chartsSvg).toContain('chart-waterfall-step');
    expect(chartsSvg).toContain('chart-treemap-tile');
    expect(chartsSvg).toContain('chart-gauge-value');
    expect(chartsSvg).toContain('chart-heatmap-cell');
    expect(chartsSvg).toContain('chart-sankey-link');
    expect(chartsSvg).toContain('chart-stacked-bar');

    univer.dispose();
  });

  it('provides FBoardMindMap, FBoardMindMapNode, FBoardTable, FBoardChart, FBoardPermission & FBoardElementPermission with strict mutation enforcement', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const board = univerAPI.createBoard({ id: 'board-pro-facade', name: 'Pro Facade Spec' });
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const selectionService = injector.get(IBoardSelectionService);

    // 1. FBoard template, resource & LaTeX helpers
    expect(board.applyTemplate('system-architecture')).toBe(true);
    expect(board.getFrames().length).toBe(3);

    const latexInserted = board.insertLatex('\\sum_{i=1}^{n} x_{i}^{2}', {
      id: 'f-latex-1',
      x: 120,
      y: 800,
    });
    expect(latexInserted?.type).toBe('latex');
    expect(board.getElementById('f-latex-1')?.type).toBe('latex');

    const resInserted = board.insertResource('#resource=cloud-arch/object-storage', {
      id: 'f-res-1',
      x: 420,
      y: 800,
    });
    expect(resInserted?.resourceUri).toBe('#resource=cloud-arch/object-storage');
    expect(board.insertResource('#resource=unknown/missing')).toBeNull();

    // 2. FBoardMindMap & FBoardMindMapNode
    board.addElements([{ id: 'mm-root-1', type: 'mindmap', text: '架构治理总纲', x: 100, y: 1000 }]);
    const mindmaps = board.getMindMaps();
    expect(mindmaps).toHaveLength(1);
    expect(mindmaps[0]).toBeInstanceOf(FBoardMindMap);

    const rootNode = mindmaps[0].getRoot();
    expect(rootNode).toBeInstanceOf(FBoardMindMapNode);
    expect(rootNode.getText()).toBe('架构治理总纲');

    const childA = rootNode.addChild('高可用容灾');
    expect(childA).not.toBeNull();
    const childB = childA!.addSibling('全链路压测');
    expect(childB).not.toBeNull();
    expect(mindmaps[0].getNodes()).toHaveLength(3);

    expect(rootNode.setCollapsed(true)).toBe(true);
    expect(rootNode.isCollapsed()).toBe(true);
    expect(mindmaps[0].expandAll()).toBe(true);
    expect(rootNode.isCollapsed()).toBe(false);
    expect(mindmaps[0].layout({ horizontalGap: 48 })).toBe(true);

    // 3. FBoardTable
    const tables = board.getTables();
    expect(tables.length).toBeGreaterThanOrEqual(1);
    const fTable = tables[0];
    expect(fTable).toBeInstanceOf(FBoardTable);
    const initialRows = fTable.getRowCount();
    const initialCols = fTable.getColumnCount();

    expect(fTable.insertRow(undefined, ['对象存储集群', '30,000', 'P99 < 35ms', '99.999%'])).toBe(true);
    expect(fTable.getRowCount()).toBe(initialRows + 1);
    expect(fTable.setCellValue(0, 1, '80,000')).toBe(true);
    expect(fTable.getCellValue(0, 1)).toBe('80,000');
    expect(fTable.insertColumn(undefined, '负责人', 'SRE')).toBe(true);
    expect(fTable.getColumnCount()).toBe(initialCols + 1);
    expect(fTable.deleteColumn(initialCols)).toBe(true);
    expect(fTable.deleteRow(initialRows)).toBe(true);

    // 4. FBoardChart
    board.addElements([{ id: 'f-chart-1', type: 'chart', chartType: 'bar', title: 'QPS 漏斗' }]);
    const charts = board.getCharts();
    const fChart = charts.find((c) => c.getId() === 'f-chart-1')!;
    expect(fChart).toBeInstanceOf(FBoardChart);
    expect(fChart.setChartType('funnel')).toBe(true);
    expect(fChart.getChartType()).toBe('funnel');
    expect(
      fChart.updateData(
        ['曝光', '点击', '下单'],
        [{ name: '转化', values: [1000, 420, 130] }]
      )
    ).toBe(true);
    expect(fChart.getCategories()).toEqual(['曝光', '点击', '下单']);

    // 5. FBoardPermission & FBoardElementPermission enforced in commands AND direct mutations
    const perm = board.getPermission();
    expect(perm).toBeInstanceOf(FBoardPermission);
    const elPerm = board.getElementPermission('f-latex-1');
    expect(elPerm).toBeInstanceOf(FBoardElementPermission);

    // 5a. Element lock enforcement
    expect(elPerm.setLocked(true)).toBe(true);
    expect(elPerm.isLocked()).toBe(true);
    expect(elPerm.canEdit()).toBe(false);
    expect(board.updateElement('f-latex-1', { latex: 'x=0' })).toBe(false);
    expect(board.deleteElements(['f-latex-1'])).toBe(false);

    // Direct mutation attempting to tamper with locked element is rejected
    const tamperedSnap = board.save();
    tamperedSnap.elements['f-latex-1'] = {
      ...(tamperedSnap.elements['f-latex-1'] as typeof latexInserted & object),
      latex: 'tampered',
    };
    expect(
      commandService.syncExecuteCommand(ApplyBoardSnapshotMutation.id, {
        unitId: board.getId(),
        snapshot: tamperedSnap,
      })
    ).toBe(false);

    expect(elPerm.setLocked(false)).toBe(true);
    expect(board.updateElement('f-latex-1', { latex: 'E = mc^{2}' })).toBe(true);

    // 5b. Frame-level editors enforcement
    selectionService.setCurrentUserId('user-outsider', '外部访客');
    expect(perm.setFrameEditors('tpl-frame-ingress', ['user-architect'])).toBe(true);
    expect(perm.canEditElement('tpl-arch-gw', 'user-outsider')).toBe(false);
    expect(perm.canEditElement('tpl-arch-gw', 'user-architect')).toBe(true);

    // Outsider cannot modify or add elements inside tpl-frame-ingress
    expect(board.updateElement('tpl-arch-gw', { caption: '非法修改' })).toBe(false);
    expect(
      board.addElements([
        {
          id: 'unauthorized-sticky',
          type: 'sticky',
          text: '无权限写入',
          frameId: 'tpl-frame-ingress',
          x: 120,
          y: 120,
        },
      ])
    ).toBe(false);

    // Authorized frame editor succeeds
    selectionService.setCurrentUserId('user-architect', '架构负责人');
    expect(board.updateElement('tpl-arch-gw', { caption: '已授权网关调整' })).toBe(true);

    // 5c. Whole-board readOnly enforcement
    expect(perm.setReadOnly(true)).toBe(true);
    expect(perm.isReadOnly()).toBe(true);
    expect(board.addElements([{ type: 'sticky', text: '只读拦截' }])).toBe(false);
    expect(board.deleteElements(['f-latex-1'])).toBe(false);

    expect(perm.setReadOnly(false)).toBe(true);
    expect(board.addElements([{ id: 'unlocked-ok', type: 'sticky', text: '解除只读后写入' }])).toBe(
      true
    );

    univer.dispose();
  });
});
