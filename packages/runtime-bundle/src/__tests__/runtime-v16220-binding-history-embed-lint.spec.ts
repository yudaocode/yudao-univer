import fs from 'node:fs';
import path from 'node:path';
import type { IDocumentData, IWorkbookData } from '@univerjs/core';
import { createDefaultBaseUnitData, type IBaseUnitData } from '@yudaocode/univer-bases';
import {
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  type IBoardConnectorElement,
  type IBoardShapeElement,
  type IBoardUnitData,
} from '@yudaocode/univer-boards';
import {
  buildStructuredDocData,
  insertCalloutIntoSnapshot,
  insertLiveFormulaIntoSnapshot,
} from '@yudaocode/univer-docs';
import {
  createDefaultElement,
  createDefaultPdfUnitData,
  type IPdfTableElement,
  type IPdfUnitData,
  PdfElementType,
} from '@yudaocode/univer-pdfs';
import {
  createDefaultSlideUnitData,
  type ISlideGroupElement,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
} from '@yudaocode/univer-slides';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it } from 'vitest';
import { io as browserBasesIo } from '../../browser-src/bases';
import { io as browserBoardsIo } from '../../browser-src/boards';
import { io as browserDocsIo } from '../../browser-src/docs';
import { io as browserPdfIo } from '../../browser-src/pdf';
import { io as browserSheetsIo } from '../../browser-src/sheets';
import { io as browserSlidesIo } from '../../browser-src/slides';
import {
  attachComparisonFacade,
  attachEmbedFacade,
  createEmbedRegistry,
  createHtmlDataBindingEngine,
  createRevisionHistoryStore,
  createStaticResourceCatalog,
  createUnitComparisonFacade,
  createUniverAgentTooling,
  createVersionHistoryController,
  type DesignerType,
  EmbedBlockView,
  FUnitComparison,
  formatStaticResourceRef,
  groupRevisionsByTimeWindow,
  inspectBoardConnectorRouteLint,
  inspectSlideGlyphInkLint,
  mountBoundHtmlView,
  mountEmbedBlockView,
  mountVersionHistoryDrawer,
  nameVersionMilestone,
  openEmbedTargetPicker,
  parseStaticResourceRef,
  parseUnitResourceRef,
  renderUnitScreenshotSvg,
  resetSharedEmbedRegistry,
  resetSharedStaticResourceCatalog,
  VersionHistoryDrawer,
} from '../index';

const pkgRoot = path.resolve(__dirname, '../..');
const RAW_EMOJI_RE = /\p{Extended_Pictographic}/u;

afterEach(() => {
  resetSharedEmbedRegistry();
  resetSharedStaticResourceCatalog();
});

describe('Wave 2 Cross-Engine Infrastructure (v1.6.220)', () => {
  describe('1. Multi-Unit Two-Way HTML Data Binding Engine (Sheets + Bases)', () => {
    it('binds data-univer-cell-text, data-univer-cell-model two-way inputs, range/cell subscribers, insertRowsWithValues, Base records, and prepareToLeave/resume/inspect', () => {
      const pricingWb: Partial<IWorkbookData> = {
        id: 'wb-pricing',
        name: 'PricingSheet',
        styles: {
          currencyStyle: { n: { pattern: '$#,##0.00' }, bl: 1 },
        },
        sheetOrder: ['s-quote', 's-rates'],
        sheets: {
          's-quote': {
            id: 's-quote',
            name: 'Quote Summary',
            cellData: {
              0: { 0: { v: 'Item' }, 1: { v: 'Amount' } },
              1: { 0: { v: 'Core Platform' }, 1: { v: 1200 } },
              2: { 0: { v: 'Analytics Addon' }, 1: { v: 800 } },
              3: {
                0: { v: 'Subtotal' },
                1: { f: '=SUM(B2:B3)', s: 'currencyStyle' },
              },
              4: {
                0: { v: 'DiscountQty' },
                1: { v: 2 },
                2: { v: true },
                3: { v: 'Enterprise' },
                4: { v: 'Initial note' },
              },
              5: {
                0: { v: 'TotalAfterMultiplier' },
                1: { f: '=B4*B5', s: 'currencyStyle' },
              },
            },
          },
          's-rates': {
            id: 's-rates',
            name: 'TaxRates',
            cellData: {
              0: { 0: { v: 'Region' }, 1: { v: 'Rate' } },
              1: { 0: { v: 'CN' }, 1: { v: 0.06 } },
            },
          },
        },
      };

      const crmBase: IBaseUnitData = createDefaultBaseUnitData({
        id: 'base-crm',
        name: 'CustomerBase',
      });
      const baseTableId = crmBase.activeTableId;
      const baseTable = crmBase.tables[baseTableId];
      baseTable.fields.fld_seats = {
        id: 'fld_seats',
        name: 'Seats',
        type: 'number',
      };
      baseTable.fields.fld_seat_total = {
        id: 'fld_seat_total',
        name: 'SeatTotal',
        type: 'formula',
        config: { formula: '{Seats} * 150' },
      };
      baseTable.fieldOrder.push('fld_seats', 'fld_seat_total');
      const firstRecId = baseTable.recordOrder[0];
      baseTable.records[firstRecId].cells.fld_seats = 10;

      const htmlTemplate = [
        '<div id="quote-panel">',
        '  <span id="subtotal-text" data-univer-cell-text="wb-pricing:s-quote:B4"></span>',
        '  <span id="grand-total-text" data-univer-cell-text="\'Quote Summary\'!B6"></span>',
        '  <span id="default-a1-text" data-univer-cell-text="A2"></span>',
        '  <input id="mult-input" type="number" data-univer-cell-model="wb-pricing:s-quote:B5" />',
        '  <input id="mult-range" type="range" data-univer-cell-model="wb-pricing:s-quote:B5" />',
        '  <input id="approved-chk" type="checkbox" data-univer-cell-model="wb-pricing:s-quote:C5" />',
        '  <select id="tier-select" data-univer-cell-model="wb-pricing:s-quote:D5"></select>',
        '  <textarea id="note-area" data-univer-cell-model="wb-pricing:s-quote:E5"></textarea>',
        '  <div id="sub-cell-node" data-univer-cell-subscribe="wb-pricing:s-quote:B6"></div>',
        '  <div id="sub-range-node" data-univer-range-subscribe="wb-pricing:s-quote:A1:B3"></div>',
        `  <input id="base-seats-input" type="number" data-univer-cell-model="base:base-crm:${baseTableId}:${firstRecId}:fld_seats" />`,
        `  <span id="base-total-text" data-univer-cell-text="base:base-crm:${baseTableId}:${firstRecId}:fld_seat_total"></span>`,
        '  <span id="broken-node" data-univer-cell-text="wb-missing:Sheet1!Z99"></span>',
        '</div>',
      ].join('\n');

      const container = {} as HTMLElement;
      const view = mountBoundHtmlView(container, {
        html: htmlTemplate,
        defaultUnitId: 'wb-pricing',
        defaultSheetId: 's-quote',
        workbooks: { 'wb-pricing': pricingWb },
        bases: { 'base-crm': crmBase },
      });

      const cellDomEvents: unknown[] = [];
      const rangeDomEvents: unknown[] = [];
      view.querySelector('#sub-cell-node').addEventListener('univer:cell-change', (ev: any) => {
        cellDomEvents.push(ev.detail);
      });
      view.querySelector('#sub-range-node').addEventListener('univer:range-change', (ev: any) => {
        rangeDomEvents.push(ev.detail);
      });

      const programmaticCellChanges: number[] = [];
      const unsubCell = view.onCellChange('wb-pricing:s-quote:B6', (st) => {
        programmaticCellChanges.push(Number(st.rawValue));
      });
      const programmaticRangeRowCounts: number[] = [];
      const unsubRange = view.onRangeChange('wb-pricing:s-quote:A1:B5', (rng) => {
        programmaticRangeRowCounts.push(rng.rowCount);
      });

      // Verify initial formula evaluation & formatted text sync
      expect(view.querySelector('#subtotal-text').textContent).toBe('$2,000.00');
      expect(view.querySelector('#grand-total-text').textContent).toBe('$4,000.00');
      expect(view.querySelector('#default-a1-text').textContent).toBe('Core Platform');
      expect(view.querySelector('#mult-input').value).toBe('2');
      expect(view.querySelector('#approved-chk').checked).toBe(true);
      expect(view.querySelector('#base-seats-input').value).toBe('10');
      expect(view.querySelector('#base-total-text').textContent).toBe('1500');

      // Two-way model write on <input type="number"> cascades formula B6 and updates <input type="range"> & DOM text
      const multInput = view.querySelector('#mult-input');
      multInput.value = '3';
      multInput.dispatchEvent({ type: 'input' });

      expect(view.getCellState('wb-pricing:s-quote:B5').rawValue).toBe(3);
      expect(view.getCellState('wb-pricing:s-quote:B6').rawValue).toBe(6000);
      expect(view.querySelector('#grand-total-text').textContent).toBe('$6,000.00');
      expect(view.querySelector('#mult-range').value).toBe('3');
      expect(programmaticCellChanges).toContain(6000);
      expect(cellDomEvents.length).toBeGreaterThanOrEqual(1);

      // Checkbox, select, textarea two-way model sync
      const chk = view.querySelector('#approved-chk');
      chk.checked = false;
      chk.dispatchEvent({ type: 'change' });
      expect(view.getCellState('wb-pricing:s-quote:C5').rawValue).toBe(false);

      const sel = view.querySelector('#tier-select');
      sel.value = 'Strategic';
      sel.dispatchEvent({ type: 'change' });
      expect(view.getCellState('wb-pricing:s-quote:D5').displayText).toBe('Strategic');

      const noteArea = view.querySelector('#note-area');
      noteArea.value = 'Approved for annual billing';
      noteArea.dispatchEvent({ type: 'input' });
      expect(view.getCellState('wb-pricing:s-quote:E5').displayText).toBe(
        'Approved for annual billing'
      );

      // Base cell two-way reactive binding recalculates Base formula field
      const baseSeatsInput = view.querySelector('#base-seats-input');
      baseSeatsInput.value = '24';
      baseSeatsInput.dispatchEvent({ type: 'input' });
      expect(view.querySelector('#base-total-text').textContent).toBe('3600');
      expect(
        view.getBaseSnapshot('base-crm')?.tables[baseTableId].records[firstRecId].cells.fld_seats
      ).toBe(24);

      // insertRowsWithValues shifts Subtotal & Multiplier rows down and widens =SUM(B2:B3) -> =SUM(B2:B5)
      const insertRes = view.insertRowsWithValues('wb-pricing:s-quote:A2:B3', [
        ['Security Pack', 500],
        ['Dedicated SLA', 500],
      ]);
      expect(insertRes.insertedCount).toBe(2);
      // Subtotal moved from B4 -> B6; new subtotal = 1200 + 800 + 500 + 500 = 3000
      const shiftedSubtotal = view.getCellState('wb-pricing:s-quote:B6');
      expect(shiftedSubtotal.formula).toBe('=SUM(B2:B5)');
      expect(shiftedSubtotal.rawValue).toBe(3000);
      expect(rangeDomEvents.length).toBeGreaterThanOrEqual(1);
      expect(programmaticRangeRowCounts.length).toBeGreaterThanOrEqual(1);

      // Inspect active bindings, broken refs, and listener counts across prepareToLeave / resume
      const beforeLeave = view.inspect();
      expect(beforeLeave.listenerCounts.domInputListeners).toBe(6);
      expect(beforeLeave.brokenRefs.some((b) => b.spec === 'wb-missing:Sheet1!Z99')).toBe(true);

      // Edit input value without dispatching before prepareToLeave -> captured as pending edit & listeners detached
      noteArea.value = 'Edited just before route leave';
      view.prepareToLeave();
      expect(view.isPaused()).toBe(true);
      expect(view.inspect().listenerCounts.domInputListeners).toBe(0);

      // Resume flushes preserved pending edit and re-attaches DOM listeners
      view.resume();
      expect(view.isPaused()).toBe(false);
      expect(view.inspect().listenerCounts.domInputListeners).toBe(6);
      expect(view.getCellState('wb-pricing:s-quote:E7').displayText).toBe(
        'Edited just before route leave'
      );

      unsubCell();
      unsubRange();
      view.dispose();
      expect(view.inspect().disposed).toBe(true);
      expect(view.inspect().listenerCounts.total).toBe(0);
    });
  });

  describe('2. Universal 6-Engine Version History Timeline Service & Interactive UI Drawer', () => {
    it('groups rapid saves by time window, pins milestones, renders 3-color semantic diffs without raw emojis, and restores non-destructively across all 6 engines', () => {
      // Verify zero raw emojis in new .tsx UI files
      const vHistoryTsx = fs.readFileSync(
        path.join(pkgRoot, 'src/version-history-ui.tsx'),
        'utf8'
      );
      const embedUiTsx = fs.readFileSync(path.join(pkgRoot, 'src/embed-block-ui.tsx'), 'utf8');
      expect(RAW_EMOJI_RE.test(vHistoryTsx)).toBe(false);
      expect(RAW_EMOJI_RE.test(embedUiTsx)).toBe(false);

      // Verify time-window grouping + milestone pinning
      const store = createRevisionHistoryStore();
      const wb0: Partial<IWorkbookData> = {
        id: 'wb-hist',
        sheetOrder: ['s1'],
        sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: 10 } } } } },
      };
      store.createUnitBaseline('wb-hist', 'excel', wb0, 'alice');

      const pushEdit = (val: number, author: string, iso: string, label?: string) =>
        store.submitChangeset(
          'wb-hist',
          {
            id: 'wb-hist',
            sheetOrder: ['s1'],
            sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: val } } } } },
          },
          { author, timestamp: iso, ...(label ? { label } : {}) }
        );

      pushEdit(20, 'alice', '2026-12-06T10:00:00Z'); // rev 1
      pushEdit(30, 'alice', '2026-12-06T10:02:00Z'); // rev 2 (within 5m -> grouped with rev 1 & 3)
      pushEdit(40, 'alice', '2026-12-06T10:04:00Z'); // rev 3
      pushEdit(50, 'alice', '2026-12-06T10:04:30Z'); // rev 4 -> will be named milestone!
      nameVersionMilestone(store, 'wb-hist', 4, 'Q4 终审定稿');
      pushEdit(60, 'bob', '2026-12-06T10:05:00Z'); // rev 5 (different author)
      pushEdit(70, 'bob', '2026-12-06T10:20:00Z'); // rev 6 (> 5m later)

      const grouped = groupRevisionsByTimeWindow(store.listRevisions('wb-hist'), {
        windowMs: 5 * 60 * 1000,
      });
      // Expected groups (desc): rev 6 (bob), rev 5 (bob), milestone rev 4 (Q4 终审定稿), auto-group rev 1..3 (alice, 3 revs), baseline rev 0
      expect(grouped).toHaveLength(5);
      const milestoneGroup = grouped.find((g) => g.headRevision === 4);
      expect(milestoneGroup?.isMilestone).toBe(true);
      expect(milestoneGroup?.label).toBe('Q4 终审定稿');
      const aliceAutoGroup = grouped.find((g) => g.startRevision === 1 && g.endRevision === 3);
      expect(aliceAutoGroup?.revisionCount).toBe(3);

      // Exercise createVersionHistoryController & VersionHistoryDrawer across all 6 engines
      const engineMutations: Array<{
        unitType: DesignerType;
        v0: unknown;
        v1: unknown;
      }> = [
        {
          unitType: 'excel',
          v0: {
            id: 'u-xl',
            sheetOrder: ['s1'],
            sheets: {
              s1: {
                id: 's1',
                name: 'Ledger',
                cellData: { 0: { 0: { v: 'Old' }, 1: { v: 'RemoveMe' } } },
              },
            },
          },
          v1: {
            id: 'u-xl',
            sheetOrder: ['s1'],
            sheets: {
              s1: {
                id: 's1',
                name: 'Ledger',
                cellData: { 0: { 0: { v: 'Updated' }, 2: { v: 'AddedCell' } } },
              },
            },
          },
        },
        {
          unitType: 'word',
          v0: buildStructuredDocData({
            id: 'u-doc',
            title: 'Draft v1',
            blocks: [{ kind: 'paragraph', segments: [{ text: 'First clause' }] }],
          }),
          v1: buildStructuredDocData({
            id: 'u-doc',
            title: 'Draft v2',
            blocks: [
              { kind: 'paragraph', segments: [{ text: 'Updated first clause' }] },
              { kind: 'paragraph', segments: [{ text: 'Added second clause' }] },
            ],
          }),
        },
        {
          unitType: 'pdf',
          v0: createDefaultPdfUnitData({ id: 'u-pdf', name: 'Invoice v1' }),
          v1: (() => {
            const p = createDefaultPdfUnitData({ id: 'u-pdf', name: 'Invoice v2' });
            const pid = p.document.pageOrder[0];
            const el = createDefaultElement(PdfElementType.TEXT, {
              id: 'pdf-txt-1',
              content: 'Approved Stamp Note',
            });
            p.editState.elementsByPage[pid] = { [el.id]: el };
            p.editState.elementOrderByPage[pid] = [el.id];
            return p;
          })(),
        },
        {
          unitType: 'bases',
          v0: createDefaultBaseUnitData({ id: 'u-base', name: 'Tasks v1' }),
          v1: (() => {
            const b = createDefaultBaseUnitData({ id: 'u-base', name: 'Tasks v2' });
            const tid = b.activeTableId;
            b.tables[tid].fields.fld_extra = { id: 'fld_extra', name: 'Budget', type: 'number' };
            b.tables[tid].fieldOrder.push('fld_extra');
            return b;
          })(),
        },
        {
          unitType: 'slides',
          v0: createDefaultSlideUnitData({ id: 'u-slides', name: 'Deck v1' }),
          v1: (() => {
            const d = createDefaultSlideUnitData({ id: 'u-slides', name: 'Deck v2' });
            const sid = d.slideOrder[0];
            d.slides[sid].title = 'Updated Cover Slide';
            return d;
          })(),
        },
        {
          unitType: 'boards',
          v0: createDefaultBoardUnitData({ id: 'u-board', name: 'Board v1' }),
          v1: (() => {
            const b = createDefaultBoardUnitData({ id: 'u-board', name: 'Board v2' });
            const sticky = createDefaultBoardElement('sticky', {
              id: 'st-new',
              text: 'Architecture review item',
            });
            b.elements[sticky.id] = sticky;
            b.elementOrder.push(sticky.id);
            return b;
          })(),
        },
      ];

      for (const item of engineMutations) {
        let restoredPayload: unknown = null;
        const controller = createVersionHistoryController({
          unitId: `hist-${item.unitType}`,
          unitType: item.unitType,
          initialSnapshot: item.v0,
          author: 'reviewer',
          onRestoreSnapshot: (snap) => {
            restoredPayload = snap;
          },
        });

        controller.recordChangeset(item.v1, { author: 'reviewer' });
        const milestone = controller.createMilestone(`${item.unitType}-v1.0`, 'lead');
        expect(milestone.isMilestone).toBe(true);

        const onlyMilestones = controller.listTimelineGroups({ onlyMilestones: true });
        expect(onlyMilestones).toHaveLength(1);
        expect(onlyMilestones[0].label).toBe(`${item.unitType}-v1.0`);

        const drawer = mountVersionHistoryDrawer({} as HTMLElement, {
          controller,
          defaultSelectedRevision: 1,
          defaultBaseRevision: 0,
        });

        const html = renderToStaticMarkup(drawer.getElement());
        expect(html).toContain('恢复此版本');
        expect(html).toContain('上一处差异');
        expect(html).toContain('下一处差异');

        if (item.unitType === 'excel') {
          // Verify all 3 semantic diff colors (#16a34a added, #dc2626 removed, #2563eb modified)
          expect(html).toContain('#16a34a');
          expect(html).toContain('#dc2626');
          expect(html).toContain('#2563eb');
          expect(drawer.nextDiff()).toBeGreaterThanOrEqual(0);
          expect(drawer.prevDiff()).toBeGreaterThanOrEqual(0);
        }

        // Also test SSR component directly
        const ssrMarkup = renderToStaticMarkup(
          React.createElement(VersionHistoryDrawer, { controller })
        );
        expect(ssrMarkup).toContain('data-univer-version-history="drawer"');

        // Non-destructive restore appends revision 3 while keeping revisions 0..2 intact
        drawer.selectRevision(0, 1);
        const restored = drawer.restoreSelectedVersion('auditor');
        expect(restored.revision).toBe(3);
        expect(restored.record.restoredFromRevision).toBe(0);
        expect(restoredPayload).not.toBeNull();
        expect(controller.listRevisions()).toHaveLength(4);

        drawer.dispose();
      }
    });
  });

  describe('3. Interactive EmbedBlockView, EmbedTargetPickerModal & StaticResourceCatalog', () => {
    it('renders reactive cross-engine EmbedBlockView cards, navigates locally without mutating persisted displayTarget, and picks targets from registry', () => {
      // Ensure backward compatibility guard on parseUnitResourceRef
      expect(() => parseUnitResourceRef('#unit=wb-1&type=slide')).toThrow(/Invalid unit type/);

      const registry = createEmbedRegistry();
      const wbSnap: Partial<IWorkbookData> = {
        id: 'wb-kpi',
        name: 'KPI 经营看板',
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Summary',
            cellData: {
              0: { 0: { v: 'Metric' }, 1: { v: 'Q4' } },
              1: { 0: { v: 'ARR' }, 1: { v: 320 } },
              2: { 0: { v: 'Expansion' }, 1: { v: 180 } },
            },
          },
          s2: {
            id: 's2',
            name: 'Regional',
            cellData: {
              0: { 0: { v: 'Area' }, 1: { v: 'Sales' } },
              1: { 0: { v: 'East' }, 1: { v: 210 } },
            },
          },
        },
      };
      const boardSnap = createDefaultBoardUnitData({ id: 'board-topo', name: '拓扑架构图' });

      registry.registerUnit('wb-kpi', 'excel', wbSnap);
      registry.registerUnit('board-topo', 'boards', boardSnap);
      registry.registerUnit(
        'doc-host',
        'word',
        buildStructuredDocData({ id: 'doc-host', title: 'Host Document' })
      );

      // Target picker filters and returns structured embed target spec
      const picker = openEmbedTargetPicker({
        registry,
        hostUnitId: 'doc-host',
        defaultFilterType: 'excel',
      });
      const pickerHtml = renderToStaticMarkup(picker.getElement());
      expect(pickerHtml).toContain('插入跨引擎动态嵌入块');
      expect(pickerHtml).toContain('KPI 经营看板');

      picker.setDisplayTarget('Summary!A1:B3');
      picker.setFormula('=SUM([wb-kpi]Summary!B2:B3)');
      const picked = picker.confirm();
      expect(picked).toEqual({
        resourceRef: '#unit=wb-kpi&type=sheet',
        targetUnitId: 'wb-kpi',
        targetUnitType: 'excel',
        displayTarget: 'Summary!A1:B3',
        formula: '=SUM([wb-kpi]Summary!B2:B3)',
      });

      const facade = attachEmbedFacade(
        { getActiveDocument: () => ({ getId: () => 'doc-host' }) },
        registry
      );
      const embed = facade.createEmbed({
        resourceRef: picked.resourceRef,
        displayTarget: picked.displayTarget,
        formula: picked.formula,
      });
      expect(embed.getFormulaResult()).toBe(500);

      const blockHandle = mountEmbedBlockView({} as HTMLElement, { embed });
      const initialMarkup = renderToStaticMarkup(blockHandle.getElement());
      expect(initialMarkup).toContain('表格');
      expect(initialMarkup).toContain('KPI 经营看板');
      expect(initialMarkup).toContain('500');
      expect(initialMarkup).toContain('ARR');

      // Transient local navigation switches preview to Regional without mutating persisted displayTarget
      blockHandle.navigateLocal('Regional!A1:B2');
      expect(embed.getDisplayTarget()).toBe('Summary!A1:B3');
      expect(renderToStaticMarkup(blockHandle.getElement())).toContain('East');

      // Updating source unit snapshot automatically updates formula result & refreshCount
      registry.updateUnitSnapshot('wb-kpi', {
        ...wbSnap,
        sheets: {
          ...wbSnap.sheets,
          s1: {
            id: 's1',
            name: 'Summary',
            cellData: {
              0: { 0: { v: 'Metric' }, 1: { v: 'Q4' } },
              1: { 0: { v: 'ARR' }, 1: { v: 600 } },
              2: { 0: { v: 'Expansion' }, 1: { v: 250 } },
            },
          },
        },
      });
      expect(embed.getFormulaResult()).toBe(850);
      expect(blockHandle.getState().payload.formulaResult).toBe(850);
      expect(blockHandle.getState().payload.refreshCount).toBeGreaterThanOrEqual(1);

      // Activate-in-place & Fullscreen modal toggles
      blockHandle.setActivatedInPlace(true);
      blockHandle.setFullscreen(true);
      const fsMarkup = renderToStaticMarkup(blockHandle.getElement());
      expect(fsMarkup).toContain('data-embed-fullscreen-modal="backdrop"');
      expect(fsMarkup).toContain('退出编辑');

      // Board vector SVG preview in EmbedBlockView
      const boardEmbed = facade.createEmbed({
        resourceRef: '#unit=board-topo&type=boards',
      });
      const boardMarkup = renderToStaticMarkup(
        React.createElement(EmbedBlockView, { embed: boardEmbed, registry })
      );
      expect(boardMarkup).toContain('白板');
      expect(boardMarkup).toContain('data:image/svg+xml;base64,');

      blockHandle.dispose();
    });

    it('parses/formats #resource=<packId>/<itemId> URIs and resolves vector SVGs from StaticResourceCatalog', () => {
      const formatted = formatStaticResourceRef({
        packId: 'cloud-arch',
        itemId: 'api-gateway',
        color: '#059669',
        size: 64,
      });
      expect(formatted).toBe('#resource=cloud-arch/api-gateway?color=%23059669&size=64');
      const parsed = parseStaticResourceRef(formatted);
      expect(parsed.packId).toBe('cloud-arch');
      expect(parsed.itemId).toBe('api-gateway');
      expect(parsed.color).toBe('#059669');
      expect(parsed.size).toBe(64);

      expect(() => parseStaticResourceRef('cloud-arch/api-gateway')).toThrow(/#resource=/);
      expect(() => parseStaticResourceRef('#resource=../icon')).toThrow(/Invalid packId/);
      expect(() => parseStaticResourceRef('#resource=../secret/icon')).toThrow(/expected exactly/);

      const catalog = createStaticResourceCatalog();
      expect(catalog.listPacks().length).toBeGreaterThanOrEqual(4);
      expect(catalog.searchResources('网关').some((i) => i.id === 'api-gateway')).toBe(true);

      const resolvedSvg = catalog.resolveSvg(formatted);
      expect(resolvedSvg).toContain('<svg');
      expect(resolvedSvg).toContain('width="64"');
      expect(resolvedSvg).toContain('#059669');

      const dataUri = catalog.resolveDataUri('#resource=flowchart-bpmn/start-event');
      expect(dataUri.startsWith('data:image/svg+xml;base64,')).toBe(true);

      // Register custom cross-engine vector pack
      catalog.registerPack({
        id: 'finance-seals',
        title: '财务专用矢量图章',
        items: [
          {
            id: 'paid-badge',
            name: 'Paid Stamp',
            titleZh: '已付讫印章',
            keywords: ['paid', '财务', '已付讫'],
            defaultWidth: 120,
            defaultHeight: 60,
            svg: '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60" viewBox="0 0 120 60"><rect x="2" y="2" width="116" height="56" rx="8" fill="#f0fdf4" stroke="#16a34a" stroke-width="2"/><text x="60" y="36" text-anchor="middle" fill="currentColor">PAID</text></svg>',
          },
        ],
      });
      const customSvg = catalog.resolveSvg('#resource=finance-seals/paid-badge?color=%23dc2626');
      expect(customSvg).toContain('#dc2626');
    });
  });

  describe('4. Deterministic 6-Engine Unit Screenshot + Slide Glyph-Ink Lint + Board Connector Route Lint', () => {
    it('renders deterministic standalone SVG screenshots across all 6 engines including Slide contact sheets and Board focusBounds', () => {
      // 1. Excel with merged cells, styles & chart overlay
      const wb: Partial<IWorkbookData> = {
        id: 'wb-shot',
        name: 'Q4 Revenue',
        styles: { hdr: { bg: { rgb: '#dbeafe' }, bl: 1, ht: 2 } },
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Revenue',
            mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }],
            cellData: {
              0: { 0: { v: 'Region KPI', s: 'hdr' } },
              1: { 0: { v: 'East' }, 1: { v: 180 } },
              2: { 0: { v: 'North' }, 1: { v: 240 } },
            },
          },
        },
      };
      const xlShot = renderUnitScreenshotSvg('excel', wb, {
        charts: [
          {
            id: 'chart-1',
            sheetId: 's1',
            chartType: 'column',
            title: 'Regional Trend',
            dataRange: 'A2:B3',
            position: { x: 220, y: 10, width: 320, height: 180 },
          } as any,
        ],
      });
      expect(xlShot.svg).toContain('data-unit-screenshot="excel"');
      expect(xlShot.svg).toContain('Region KPI');
      expect(xlShot.svg).toContain('data-floating-chart="chart-1"');
      expect(xlShot.dataUri.startsWith('data:image/svg+xml;base64,')).toBe(true);

      // 2. Word with heading, callout, paragraph & inline static resource drawing
      let docSnap: IDocumentData = buildStructuredDocData({
        id: 'doc-shot',
        title: '季度技术评审纪要',
        blocks: [
          { kind: 'paragraph', segments: [{ text: '核心网关高可用验证已完成。' }] },
          {
            kind: 'table',
            rows: [
              [{ text: '模块' }, { text: '状态' }],
              [{ text: 'API 网关' }, { text: '已上线' }],
            ],
          },
        ],
      });
      docSnap = insertCalloutIntoSnapshot(docSnap, {
        text: '所有压测指标均满足预期阈值',
      }).snapshot;
      docSnap.drawings = {
        'drw-1': {
          drawingId: 'drw-1',
          source: '#resource=cloud-arch/api-gateway',
          docTransform: { size: { width: 128, height: 96 } },
        } as any,
      };
      const wordShot = renderUnitScreenshotSvg('word', docSnap);
      expect(wordShot.svg).toContain('data-unit-screenshot="word"');
      expect(wordShot.svg).toContain('季度技术评审纪要');
      expect(wordShot.svg).toContain('data-word-table=');
      expect(wordShot.svg).toContain('data-word-callout=');
      expect(wordShot.svg).toContain('data-word-drawing="drw-1"');

      // 3. PDF with native text span + text, table, stamp, barcode elements
      const pdfSnap = createDefaultPdfUnitData({ id: 'pdf-shot', name: 'Voucher' });
      const pid = pdfSnap.document.pageOrder[0];
      pdfSnap.editState.nativeTextSpansByPage = {
        [pid]: [
          {
            id: 'sp-1',
            pageId: pid,
            pageIndex: 0,
            text: '凭证原件底板文本',
            left: 40,
            top: 36,
            width: 120,
            height: 14,
            fontSize: 12,
          },
        ],
      };
      const tblEl = createDefaultElement(PdfElementType.TABLE, {
        id: 'pdf-tbl',
        transform: { left: 40, top: 80, width: 320, height: 80 },
      }) as IPdfTableElement;
      tblEl.columns = [
        { id: 'c1', header: '科目', field: 'subject', widthRatio: 1 },
        { id: 'c2', header: '金额', field: 'amount', widthRatio: 1 },
      ];
      tblEl.rows = [['云基础设施', '¥48,000']];
      const stampEl = createDefaultElement(PdfElementType.STAMP, {
        id: 'pdf-stamp',
        transform: { left: 390, top: 60, width: 110, height: 110 },
      });
      const bcEl = createDefaultElement(PdfElementType.BARCODE, {
        id: 'pdf-bc',
        content: '20261206001',
        transform: { left: 40, top: 200, width: 180, height: 48 },
      });
      pdfSnap.editState.elementsByPage[pid] = {
        [tblEl.id]: tblEl,
        [stampEl.id]: stampEl,
        [bcEl.id]: bcEl,
      };
      pdfSnap.editState.elementOrderByPage[pid] = [tblEl.id, stampEl.id, bcEl.id];
      const pdfShot = renderUnitScreenshotSvg('pdf', pdfSnap);
      expect(pdfShot.svg).toContain('data-unit-screenshot="pdf"');
      expect(pdfShot.svg).toContain('凭证原件底板文本');
      expect(pdfShot.svg).toContain('data-pdf-type="stamp"');
      expect(pdfShot.svg).toContain('data-pdf-type="barcode"');

      // 4. Bases grid with typed pills + pivot mode
      const baseSnap = createDefaultBaseUnitData({ id: 'base-shot', name: 'Project Tracker' });
      const baseShotGrid = renderUnitScreenshotSvg('bases', baseSnap, { mode: 'grid' });
      expect(baseShotGrid.svg).toContain('data-bases-mode="grid"');
      expect(baseShotGrid.svg).toContain('data-typed-pill=');
      const baseShotPivot = renderUnitScreenshotSvg('bases', baseSnap, { mode: 'pivot' });
      expect(baseShotPivot.svg).toContain('data-bases-mode="pivot"');

      // 5. Slides single slide + 2-column multi-slide contact sheet
      const deckSnap = createDefaultSlideUnitData({ id: 'deck-shot', name: 'Roadmap Deck' });
      deckSnap.slides['slide-2'] = {
        id: 'slide-2',
        title: 'Milestone Timeline',
        layoutId: 'blank',
        animations: [],
        elementOrder: [],
        elements: {},
      };
      deckSnap.slideOrder.push('slide-2');
      const slideSingle = renderUnitScreenshotSvg('slides', deckSnap, { slideIndex: 0 });
      expect(slideSingle.svg).toContain('data-unit-screenshot="slides"');
      expect(slideSingle.metadata.mode).toBe('single');

      const slideContact = renderUnitScreenshotSvg('slides', deckSnap, {
        contactSheetColumns: 2,
      });
      expect(slideContact.svg).toContain('data-contact-sheet="true"');
      expect(slideContact.svg).toContain('data-contact-slide="slide-2"');
      expect(slideContact.pageCount).toBe(deckSnap.slideOrder.length);

      // 6. Boards with focusBounds
      const boardSnap = createDefaultBoardUnitData({ id: 'board-shot', name: 'Canvas' });
      const n1 = createDefaultBoardElement('shape', { id: 'n1', x: 100, y: 100, width: 140, height: 70 });
      boardSnap.elements.n1 = n1;
      boardSnap.elementOrder.push('n1');
      const boardFocused = renderUnitScreenshotSvg('boards', boardSnap, {
        focusBounds: { x: 60, y: 60, width: 240, height: 160 },
      });
      expect(boardFocused.svg).toContain('viewBox="60 60 240 160"');
      expect(boardFocused.width).toBe(240);
      expect(boardFocused.height).toBe(160);
    });

    it('detects text-off-page, text-escapes-container, and text-overlaps-text (including group children) with deterministic fingerprints in inspectSlideGlyphInkLint', () => {
      const deck = createDefaultSlideUnitData({ id: 'deck-lint', name: 'Lint Deck' });
      const slideId = deck.slideOrder[0];
      deck.slides[slideId].elements = {};
      deck.slides[slideId].elementOrder = [];

      // 1. text-escapes-container: 3 lines of 24pt text inside a tiny 28pt-tall box
      const overflowEl: ISlideTextElement = {
        id: 'txt-overflow',
        type: 'text',
        x: 60,
        y: 60,
        width: 140,
        height: 28,
        fontSize: 24,
        text: '超长标题第一行内容\n第二行内容溢出容器\n第三行继续溢出',
      };

      // 2. text-overlaps-text: two overlapping text-bearing elements
      const overlapA: ISlideTextElement = {
        id: 'txt-overlap-a',
        type: 'text',
        x: 320,
        y: 180,
        width: 240,
        height: 60,
        fontSize: 22,
        text: '核心营业收入同比增长指标',
      };
      const overlapB: ISlideShapeElement = {
        id: 'shp-overlap-b',
        type: 'shape',
        shapeType: 'rect',
        x: 330,
        y: 182,
        width: 220,
        height: 54,
        fillColor: '#eff6ff',
        strokeColor: '#2563eb',
        strokeWidth: 1,
        fontSize: 20,
        text: '重叠覆盖的说明文字标签',
      };

      // 3. text-off-page inside a recursive 'group' placed near the right edge (x=880 on 960pt slide)
      const groupOffPage: ISlideGroupElement = {
        id: 'grp-edge',
        type: 'group',
        x: 880,
        y: 360,
        width: 180,
        height: 80,
        childExtentWidth: 180,
        childExtentHeight: 80,
        children: [
          {
            id: 'grp-child-txt',
            type: 'text',
            x: 10,
            y: 10,
            width: 160,
            height: 50,
            fontSize: 20,
            text: '超出幻灯片右边界的编组文本',
          } as ISlideTextElement,
        ],
      };

      deck.slides[slideId].elements = {
        [overflowEl.id]: overflowEl,
        [overlapA.id]: overlapA,
        [overlapB.id]: overlapB,
        [groupOffPage.id]: groupOffPage,
      };
      deck.slides[slideId].elementOrder = [
        overflowEl.id,
        overlapA.id,
        overlapB.id,
        groupOffPage.id,
      ];

      const report1 = inspectSlideGlyphInkLint(deck);
      expect(report1.healthy).toBe(false);
      const fingerprints1 = report1.issues.map((i) => i.fingerprint);
      expect(fingerprints1).toContain(`${slideId}:text-escapes-container:txt-overflow`);
      expect(fingerprints1).toContain(
        `${slideId}:text-overlaps-text:shp-overlap-b:txt-overlap-a`
      );
      expect(fingerprints1).toContain(`${slideId}:text-off-page:grp-child-txt`);

      // Reversing elementOrder produces the exact same sorted fingerprints
      deck.slides[slideId].elementOrder.reverse();
      const report2 = inspectSlideGlyphInkLint(deck);
      expect(report2.issues.map((i) => i.fingerprint)).toEqual(fingerprints1);
    });

    it('detects connector-crosses-element, connector-intersection, colliding-arrowheads, and conflicting-labels with focusBounds in inspectBoardConnectorRouteLint', () => {
      const board = createDefaultBoardUnitData({ id: 'board-lint', name: 'Connector Lint' });

      const srcNode = createDefaultBoardElement('shape', {
        id: 'node-left',
        x: 60,
        y: 120,
        width: 100,
        height: 60,
        text: 'Source',
      }) as IBoardShapeElement;
      const blockerNode = createDefaultBoardElement('shape', {
        id: 'node-middle-blocker',
        x: 240,
        y: 110,
        width: 110,
        height: 80,
        text: 'Obstacle',
      }) as IBoardShapeElement;
      const dstNode = createDefaultBoardElement('shape', {
        id: 'node-right',
        x: 450,
        y: 120,
        width: 100,
        height: 60,
        text: 'Target',
      }) as IBoardShapeElement;

      // Straight connector c-crosses cuts right through node-middle-blocker AND has label overlapping blocker
      const connCross = createDefaultBoardElement('connector', {
        id: 'c-cross',
        routeType: 'straight',
        from: { elementId: 'node-left', port: 'right' },
        to: { elementId: 'node-right', port: 'left' },
        endMarker: 'arrow',
        label: 'Crosses Obstacle',
      }) as IBoardConnectorElement;

      // Second connector c-collide approaches the exact same target port ('left' of node-right) at ~same horizontal angle -> colliding-arrowheads!
      const connCollide = createDefaultBoardElement('connector', {
        id: 'c-collide',
        routeType: 'straight',
        from: { x: 355, y: 148 },
        to: { elementId: 'node-right', port: 'left' },
        endMarker: 'arrow',
      }) as IBoardConnectorElement;

      // Vertical connector c-vertical crosses c-cross at x=200 AND its midpoint label overlaps c-horiz-label's midpoint label
      const connVert = createDefaultBoardElement('connector', {
        id: 'c-vert',
        routeType: 'straight',
        from: { x: 200, y: 40 },
        to: { x: 200, y: 260 },
        endMarker: 'arrow',
        label: 'Shared Midpoint Label A',
      }) as IBoardConnectorElement;

      const connHorizLabel = createDefaultBoardElement('connector', {
        id: 'c-horiz-label',
        routeType: 'straight',
        from: { x: 110, y: 150 },
        to: { x: 290, y: 150 },
        endMarker: 'none',
        label: 'Shared Midpoint Label B',
      }) as IBoardConnectorElement;

      const elements = [
        srcNode,
        blockerNode,
        dstNode,
        connCross,
        connCollide,
        connVert,
        connHorizLabel,
      ];
      board.elements = Object.fromEntries(elements.map((e) => [e.id, e]));
      board.elementOrder = elements.map((e) => e.id);

      const lintReport = inspectBoardConnectorRouteLint(board);
      expect(lintReport.healthy).toBe(false);
      const rulesFound = new Set(lintReport.issues.map((i) => i.rule));
      expect(rulesFound.has('connector-crosses-element')).toBe(true);
      expect(rulesFound.has('connector-intersection')).toBe(true);
      expect(rulesFound.has('colliding-arrowheads')).toBe(true);
      expect(rulesFound.has('conflicting-labels')).toBe(true);

      // Feed focusBounds from an issue straight into renderUnitScreenshotSvg('boards', board, { focusBounds })
      const firstIssue = lintReport.issues[0];
      expect(firstIssue.focusBounds.width).toBeGreaterThanOrEqual(140);
      const cropShot = renderUnitScreenshotSvg('boards', board, {
        focusBounds: firstIssue.focusBounds,
      });
      expect(cropShot.width).toBe(firstIssue.focusBounds.width);
      expect(cropShot.height).toBe(firstIssue.focusBounds.height);
    });
  });

  describe('5. New MCP Agent Tools & Browser Entry Wave 1 IO Re-exports', () => {
    it('executes screenshot, slide glyph lint, board connector lint, PDF multi-format conversion, and Base pivot query via MCP agent tooling', () => {
      const pdfUnit = createDefaultPdfUnitData({ id: 'mcp-pdf', name: 'Quarterly Statement' });
      const pageId = pdfUnit.document.pageOrder[0];
      const tbl = createDefaultElement(PdfElementType.TABLE, {
        id: 'tbl-1',
        transform: { left: 40, top: 60, width: 400, height: 100 },
      }) as IPdfTableElement;
      tbl.columns = [
        { id: 'c1', header: 'Product', field: 'product', widthRatio: 1 },
        { id: 'c2', header: 'Revenue', field: 'revenue', widthRatio: 1 },
      ];
      tbl.rows = [
        ['Sheets Engine', '128000'],
        ['Slides Engine', '96000'],
      ];
      pdfUnit.editState.elementsByPage[pageId] = { [tbl.id]: tbl };
      pdfUnit.editState.elementOrderByPage[pageId] = [tbl.id];

      const baseUnit = createDefaultBaseUnitData({ id: 'mcp-base', name: 'Sales Pipeline' });
      const slideUnit = createDefaultSlideUnitData({ id: 'mcp-slides', name: 'Exec Deck' });
      const boardUnit = createDefaultBoardUnitData({ id: 'mcp-board', name: 'System Flow' });

      const agent = createUniverAgentTooling([
        { unitId: 'mcp-pdf', unitType: 'pdf', snapshot: pdfUnit },
        { unitId: 'mcp-base', unitType: 'bases', snapshot: baseUnit },
        { unitId: 'mcp-slides', unitType: 'slides', snapshot: slideUnit },
        { unitId: 'mcp-board', unitType: 'boards', snapshot: boardUnit },
      ]);

      const toolNames = agent.listTools().map((t) => t.name);
      expect(toolNames).toEqual(
        expect.arrayContaining([
          'univer_capture_unit_screenshot',
          'univer_lint_slide_glyph_layout',
          'univer_lint_board_connector_routes',
          'univer_convert_pdf',
          'univer_query_base_pivot',
        ])
      );

      // 1. univer_capture_unit_screenshot
      const shotRes = agent.callTool('univer_capture_unit_screenshot', {
        unitId: 'mcp-slides',
        contactSheetColumns: 2,
      });
      expect(shotRes.isError).toBe(false);
      expect((shotRes.structuredResult as { svg: string }).svg).toContain('<svg');

      // 2. univer_lint_slide_glyph_layout
      const slideLintRes = agent.callTool('univer_lint_slide_glyph_layout', {
        unitId: 'mcp-slides',
      });
      expect(slideLintRes.isError).toBe(false);
      expect(typeof (slideLintRes.structuredResult as { healthy: boolean }).healthy).toBe(
        'boolean'
      );

      // 3. univer_lint_board_connector_routes
      const boardLintRes = agent.callTool('univer_lint_board_connector_routes', {
        unitId: 'mcp-board',
      });
      expect(boardLintRes.isError).toBe(false);
      expect((boardLintRes.structuredResult as { healthy: boolean }).healthy).toBe(true);

      // 4. univer_convert_pdf across docx / xlsx / pptx / csv
      for (const fmt of ['docx', 'xlsx', 'pptx'] as const) {
        const conv = agent.callTool('univer_convert_pdf', {
          unitId: 'mcp-pdf',
          format: fmt,
        });
        expect(conv.isError).toBe(false);
        const struct = conv.structuredResult as { byteLength: number; base64: string };
        expect(struct.byteLength).toBeGreaterThan(100);
        expect(struct.base64.startsWith('UEsDB')).toBe(true); // PK\x03\x04 ZIP magic in base64
      }
      const csvConv = agent.callTool('univer_convert_pdf', {
        unitId: 'mcp-pdf',
        format: 'csv',
      });
      expect(csvConv.isError).toBe(false);
      expect((csvConv.structuredResult as { csv: string }).csv).toContain('Sheets Engine');

      // 5. univer_query_base_pivot
      const pivotRes = agent.callTool('univer_query_base_pivot', {
        unitId: 'mcp-base',
      });
      expect(pivotRes.isError).toBe(false);
      expect((pivotRes.structuredResult as { chartSvg: string }).chartSvg).toContain('<svg');
    });

    it('exposes Wave 1 helpers on browser-src/{pdf,bases,slides,boards,docs,sheets}.ts io namespaces', () => {
      // pdf.ts io
      expect(typeof browserPdfIo.convertPdfUnitToXlsxBytes).toBe('function');
      expect(typeof browserPdfIo.sanitizePdfBytes).toBe('function');
      expect(typeof browserPdfIo.inspectPdfAccessibility).toBe('function');

      // bases.ts io
      expect(typeof browserBasesIo.exportBaseToPdfBytes).toBe('function');
      expect(typeof browserBasesIo.exportBasePrintHtml).toBe('function');
      expect(typeof browserBasesIo.computeBasePivotView).toBe('function');

      // slides.ts io
      expect(typeof browserSlidesIo.mergeSlideShapes).toBe('function');
      expect(typeof browserSlidesIo.findSlideDeckText).toBe('function');

      // boards.ts io
      expect(typeof browserBoardsIo.renderBoardLatexSvg).toBe('function');
      expect(typeof browserBoardsIo.exportBoardPrintHtml).toBe('function');
      expect(typeof browserBoardsIo.createBoardFromTemplate).toBe('function');
      expect(browserBoardsIo.renderBoardLatexSvg('E = mc^2')).toContain('<svg');
      expect(browserBoardsIo.createBoardFromTemplate('system-architecture').elementOrder.length).toBeGreaterThan(0);

      // docs.ts io
      expect(typeof browserDocsIo.encryptDocxBytes).toBe('function');
      expect(typeof browserDocsIo.decryptDocxBytes).toBe('function');
      expect(typeof browserDocsIo.evaluateDocLiveFormula).toBe('function');
      let docWithFormula = buildStructuredDocData({ id: 'd-formula', title: 'Formula Doc' });
      docWithFormula = insertLiveFormulaIntoSnapshot(docWithFormula, '=125*4').snapshot;
      expect(browserDocsIo.evaluateDocLiveFormula(docWithFormula, '=125*4').rawValue).toBe(500);

      // sheets.ts io
      expect(typeof browserSheetsIo.encryptXlsxBytes).toBe('function');
      expect(typeof browserSheetsIo.decryptXlsxBytes).toBe('function');
    });
  });

  describe('6. First-Class FUnitComparison Facade Across All 6 Unit Types', () => {
    it('filters, pages, and inspects distinct scopes via FUnitComparison.create, createUnitComparisonFacade, attachComparisonFacade, and attachEmbedFacade', () => {
      // 1. Excel: multiple worksheets (s-rev, s-cost, s-unchanged) + >100 check / limit slicing / immutability
      const wbBefore: Partial<IWorkbookData> = {
        id: 'wb-cmp',
        sheetOrder: ['s-rev', 's-cost', 's-unchanged'],
        sheets: {
          's-rev': {
            id: 's-rev',
            name: 'Revenue',
            cellData: {
              0: { 0: { v: 'Q1' }, 1: { v: 100 }, 2: { v: 'Obsolete' } },
            },
          },
          's-cost': {
            id: 's-cost',
            name: 'Costs',
            cellData: {
              0: { 0: { v: 50 } },
            },
          },
          's-unchanged': {
            id: 's-unchanged',
            name: 'StaticSheet',
            cellData: {
              0: { 0: { v: 'Keep' } },
            },
          },
        },
      };
      const wbAfter: Partial<IWorkbookData> = {
        id: 'wb-cmp',
        sheetOrder: ['s-rev', 's-cost', 's-unchanged'],
        sheets: {
          's-rev': {
            id: 's-rev',
            name: 'Revenue',
            cellData: {
              0: { 0: { v: 'Q1' }, 1: { v: 180 }, 3: { v: 'NewNote' } },
            },
          },
          's-cost': {
            id: 's-cost',
            name: 'Costs',
            cellData: {
              0: { 0: { v: 50 }, 1: { v: 25 }, 2: { v: 35 } },
            },
          },
          's-unchanged': {
            id: 's-unchanged',
            name: 'StaticSheet',
            cellData: {
              0: { 0: { v: 'Keep' } },
            },
          },
        },
      };

      const xlCmp = FUnitComparison.create('excel', wbBefore, wbAfter);
      expect(xlCmp).toBeInstanceOf(FUnitComparison);
      expect(xlCmp.getUnitType()).toBe('excel');
      expect(xlCmp.unitType).toBe('excel');
      expect(xlCmp.getScopes()).toEqual(['s-rev', 's-cost']);
      expect(xlCmp.getSummary()).toEqual({ added: 3, removed: 1, modified: 1, total: 5 });
      expect(xlCmp.getSummary('s-rev')).toEqual({ added: 1, removed: 1, modified: 1, total: 3 });
      expect(xlCmp.getSummary('s-cost')).toEqual({ added: 2, removed: 0, modified: 0, total: 2 });

      expect(xlCmp.getAddedEntries()).toHaveLength(3);
      expect(xlCmp.getAddedEntries(2)).toHaveLength(2);
      expect(xlCmp.getAddedEntries(0)).toEqual([]);
      expect(xlCmp.getRemovedEntries()).toHaveLength(1);
      expect(xlCmp.getRemovedEntries()[0].beforeValue).toBe('Obsolete');
      expect(xlCmp.getModifiedEntries()).toHaveLength(1);
      expect(xlCmp.getModifiedEntries()[0].afterValue).toBe(180);

      // Paging via query() without rerunning product algorithms even if caller mutates input snapshot afterward
      wbAfter.sheets!['s-rev']!.cellData![0][1] = { v: 999999 };
      const page1 = xlCmp.query({ scope: 's-rev', cursor: 0, limit: 2, detail: 'summary' });
      expect(page1.items).toHaveLength(2);
      expect(page1.totalCount).toBe(3);
      expect(page1.hasMore).toBe(true);
      expect(page1.nextCursor).toBe(2);
      expect(page1.items[0].afterValue).toBeUndefined();
      const page2 = xlCmp.query({ scope: 's-rev', cursor: page1.nextCursor!, limit: 2 });
      expect(page2.items).toHaveLength(1);
      expect(page2.hasMore).toBe(false);
      expect(xlCmp.getModifiedEntries()[0].afterValue).toBe(180);

      // 2. Word: title + paragraph + createUnitComparisonFacade helper
      const docBefore = buildStructuredDocData({
        id: 'doc-cmp',
        title: 'Contract v1',
        blocks: [
          { kind: 'paragraph', segments: [{ text: 'Clause 1' }] },
          { kind: 'paragraph', segments: [{ text: 'Legacy Clause 2' }] },
        ],
      });
      const docAfter = buildStructuredDocData({
        id: 'doc-cmp',
        title: 'Contract v2',
        blocks: [{ kind: 'paragraph', segments: [{ text: 'Clause 1 Revised' }] }],
      });
      const wordCmp = createUnitComparisonFacade('word', docBefore, docAfter);
      expect(wordCmp.getUnitType()).toBe('word');
      expect(wordCmp.getScopes()).toEqual(['title', 'paragraph']);
      expect(wordCmp.getModifiedEntries()).toHaveLength(2);
      expect(wordCmp.getRemovedEntries()).toHaveLength(1);

      // 3. PDF: multi-page + metadata scopes via attachComparisonFacade
      const pdfBefore = createDefaultPdfUnitData({ id: 'pdf-cmp', name: 'Spec PDF' });
      const pdfPage1 = pdfBefore.document.pageOrder[0];
      pdfBefore.document.pages['page-2'] = {
        ...structuredClone(pdfBefore.document.pages[pdfPage1]),
        id: 'page-2',
        rotation: 0,
      };
      pdfBefore.document.pageOrder.push('page-2');

      const pdfAfter: IPdfUnitData = structuredClone(pdfBefore);
      const pdfTxt = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-p1',
        content: 'Page 1 Stamp',
      });
      pdfAfter.editState.elementsByPage[pdfPage1] = { [pdfTxt.id]: pdfTxt };
      pdfAfter.editState.elementOrderByPage[pdfPage1] = [pdfTxt.id];
      pdfAfter.document.pages['page-2'].rotation = 90;
      pdfAfter.metadata = {
        ...pdfAfter.metadata,
        watermarkConfig: { text: 'CONFIDENTIAL', opacity: 0.2 },
      };

      const standaloneApi = attachComparisonFacade({ hostName: 'custom-host' });
      const pdfCmp = standaloneApi.compareUnits('pdf', pdfBefore, pdfAfter);
      expect(pdfCmp).toBeInstanceOf(FUnitComparison);
      expect(pdfCmp.getUnitType()).toBe('pdf');
      expect(pdfCmp.getScopes()).toEqual([pdfPage1, 'page-2', 'metadata']);
      expect(pdfCmp.getSummary(pdfPage1).added).toBe(1);
      expect(pdfCmp.getSummary('page-2').modified).toBe(1);
      expect(pdfCmp.getSummary('metadata').added).toBe(1);

      // 4. Bases: distinct tableIds via attachEmbedFacade(...).compareUnits(...)
      const baseBefore = createDefaultBaseUnitData({ id: 'base-cmp', name: 'ERP Base' });
      const tbl1 = baseBefore.activeTableId;
      baseBefore.tables['tbl-invoices'] = {
        ...structuredClone(baseBefore.tables[tbl1]),
        id: 'tbl-invoices',
        name: 'Invoices',
        primaryFieldId: 'fld_inv',
        fieldOrder: ['fld_inv'],
        fields: { fld_inv: { id: 'fld_inv', name: 'InvoiceNo', type: 'text' } },
        recordOrder: [],
        records: {},
      };
      baseBefore.tableOrder.push('tbl-invoices');

      const baseAfter: IBaseUnitData = structuredClone(baseBefore);
      baseAfter.tables[tbl1].fields.fld_priority = {
        id: 'fld_priority',
        name: 'Priority',
        type: 'singleSelect',
      };
      baseAfter.tables[tbl1].fieldOrder.push('fld_priority');
      baseAfter.tables['tbl-invoices'].records['rec-inv-1'] = {
        id: 'rec-inv-1',
        cells: { fld_inv: 'INV-2026-01' },
        createdTime: '2026-12-06T00:00:00Z',
        lastModifiedTime: '2026-12-06T00:00:00Z',
      };
      baseAfter.tables['tbl-invoices'].recordOrder.push('rec-inv-1');

      const embedHostFacade = attachEmbedFacade({}, createEmbedRegistry());
      const baseCmp = embedHostFacade.compareUnits('bases', baseBefore, baseAfter);
      expect(baseCmp.getUnitType()).toBe('bases');
      expect(baseCmp.getScopes()).toEqual([tbl1, 'tbl-invoices']);
      expect(baseCmp.getAddedEntries()).toHaveLength(2);
      expect(baseCmp.getSummary('tbl-invoices')).toEqual({
        added: 1,
        removed: 0,
        modified: 0,
        total: 1,
      });

      // 5. Slides: distinct slideIds
      const slidesBefore = createDefaultSlideUnitData({ id: 'slides-cmp', name: 'Pitch' });
      const firstSlideId = slidesBefore.slideOrder[0];
      slidesBefore.slides['slide-appendix'] = {
        id: 'slide-appendix',
        title: 'Appendix',
        layoutId: 'blank',
        animations: [],
        elementOrder: [],
        elements: {},
      };
      slidesBefore.slideOrder.push('slide-appendix');
      const slidesAfter: ISlideUnitData = structuredClone(slidesBefore);
      slidesAfter.slides[firstSlideId].title = 'Updated Cover';
      slidesAfter.slides['slide-appendix'].elements['el-note'] = {
        id: 'el-note',
        type: 'text',
        x: 40,
        y: 40,
        width: 200,
        height: 50,
        text: 'Appendix details',
      };
      slidesAfter.slides['slide-appendix'].elementOrder.push('el-note');

      const slidesCmp = FUnitComparison.create('slides', slidesBefore, slidesAfter);
      expect(slidesCmp.getUnitType()).toBe('slides');
      expect(slidesCmp.getScopes()).toEqual([firstSlideId, 'slide-appendix']);
      expect(slidesCmp.getModifiedEntries()).toHaveLength(1);
      expect(slidesCmp.getAddedEntries()).toHaveLength(1);

      // 6. Boards: distinct frameIds
      const boardBefore = createDefaultBoardUnitData({ id: 'board-cmp', name: 'Arch Board' });
      const frameA = createDefaultBoardElement('frame', {
        id: 'frame-ingestion',
        title: 'Ingestion Zone',
      });
      const frameB = createDefaultBoardElement('frame', {
        id: 'frame-serving',
        title: 'Serving Zone',
      });
      boardBefore.elements = { [frameA.id]: frameA, [frameB.id]: frameB };
      boardBefore.elementOrder = [frameA.id, frameB.id];

      const boardAfter: IBoardUnitData = structuredClone(boardBefore);
      (boardAfter.elements['frame-ingestion'] as any).title = 'Realtime Ingestion Zone';
      const stickyInB = createDefaultBoardElement('sticky', {
        id: 'sticky-serving-1',
        frameId: 'frame-serving',
        text: 'Edge cache SLA',
      });
      boardAfter.elements[stickyInB.id] = stickyInB;
      boardAfter.elementOrder.push(stickyInB.id);

      const boardCmp = FUnitComparison.create('boards', boardBefore, boardAfter);
      expect(boardCmp.getUnitType()).toBe('boards');
      expect(boardCmp.getScopes()).toEqual(['frame-ingestion', 'frame-serving']);
      expect(boardCmp.getSummary('frame-ingestion').modified).toBe(1);
      expect(boardCmp.getSummary('frame-serving').added).toBe(1);
    });
  });
});
