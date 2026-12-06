import { createDefaultBaseUnitData, type IBaseUnitData } from '@yudaocode/univer-bases';
import {
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  type IBoardConnectorElement,
  type IBoardMindmapElement,
  type IBoardTableElement,
  type IBoardUnitData,
  layoutBoardMindmap,
} from '@yudaocode/univer-boards';
import { createDefaultSlideUnitData, type ISlideUnitData } from '@yudaocode/univer-slides';
import { describe, expect, it } from 'vitest';
import {
  attachEmbedFacade,
  createEmbedRegistry,
  createUniverAgentTooling,
  formatUnitResourceRef,
  inspectUnitVisualHealth,
  parseUnitResourceRef,
} from '../index';

describe('Runtime Bundle v1.6.219: 6-Engine MCP Agent Tools, Cross-Engine Live Embed & Visual Health', () => {
  describe('1. 6-Engine MCP Agent Tooling (Bases, Slides, Boards + Worktree Drafts + API Catalog)', () => {
    it('exposes and executes Bases, Slides, and Boards MCP tools and 3-way worktree merges', () => {
      const baseSnap: IBaseUnitData = createDefaultBaseUnitData({
        id: 'base-crm',
        name: 'CRM 商机库',
      });
      const tableId = baseSnap.activeTableId;
      // Add an automation rule that stamps a note when a record is inserted
      const textField = Object.values(baseSnap.tables[tableId].fields).find(
        (f) => f.type === 'text' && !f.isPrimary
      );
      if (textField) {
        baseSnap.automations = [
          {
            id: 'auto-welcome',
            name: '新线索自动标记',
            tableId,
            enabled: true,
            trigger: 'recordCreated',
            steps: [
              {
                id: 'step-1',
                type: 'updateRecord',
                fieldUpdates: {
                  [textField.id]: '已自动分派跟进',
                },
              },
            ],
          },
        ];
      }

      const deckSnap: ISlideUnitData = createDefaultSlideUnitData({
        id: 'deck-q4',
        name: 'Q4 战略汇报',
      });
      const boardSnap: IBoardUnitData = createDefaultBoardUnitData({
        id: 'board-arch',
        name: '微服务架构白板',
      });

      const agent = createUniverAgentTooling([
        { unitId: 'base-crm', unitType: 'bases', snapshot: baseSnap },
        { unitId: 'deck-q4', unitType: 'slides', snapshot: deckSnap },
        { unitId: 'board-arch', unitType: 'boards', snapshot: boardSnap },
      ]);

      const toolNames = agent.listTools().map((t) => t.name);
      expect(toolNames).toEqual(
        expect.arrayContaining([
          'bases_list_tables',
          'bases_add_field',
          'bases_query_records',
          'bases_upsert_record',
          'bases_delete_records',
          'bases_run_automation',
          'slides_list_pages',
          'slides_add_page',
          'slides_upsert_element',
          'slides_set_notes',
          'slides_compile_dataset',
          'boards_list_elements',
          'boards_import_mermaid',
          'boards_export_mermaid',
          'boards_upsert_elements',
          'boards_layout_mindmap',
        ])
      );

      // unit_list filter by 'bases'
      const baseUnits = agent.callTool('unit_list', { unitType: 'bases' });
      expect((baseUnits.structuredResult as { count: number }).count).toBe(1);

      // bases_list_tables + bases_add_field + bases_upsert_record + bases_query_records
      const listTblRes = agent.callTool('bases_list_tables', { unitId: 'base-crm' });
      expect(listTblRes.isError).toBe(false);
      const primaryFieldId = baseSnap.tables[tableId].primaryFieldId;

      const addFldRes = agent.callTool('bases_add_field', {
        unitId: 'base-crm',
        tableId,
        fieldId: 'fld_deal_amount',
        name: '预计签约额',
        type: 'currency',
        config: { currencySymbol: '¥', precision: 0 },
      });
      expect(addFldRes.isError).toBe(false);

      const upsertRes = agent.callTool('bases_upsert_record', {
        unitId: 'base-crm',
        tableId,
        recordId: 'rec_enterprise_1',
        cells: {
          [primaryFieldId]: '华东数字孪生一期',
          预计签约额: 680000,
        },
      });
      expect(upsertRes.isError).toBe(false);
      const upsertStruct = upsertRes.structuredResult as {
        action: string;
        record: { cells: Record<string, unknown> };
      };
      expect(upsertStruct.action).toBe('inserted');
      if (textField) {
        expect(upsertStruct.record.cells[textField.id]).toBe('已自动分派跟进');
      }

      const queryRes = agent.callTool('bases_query_records', {
        unitId: 'base-crm',
        tableId,
        searchQuery: '华东数字孪生',
      });
      expect(queryRes.isError).toBe(false);
      expect((queryRes.structuredResult as { filteredRecordCount: number }).filteredRecordCount).toBe(1);

      // slides_add_page + slides_upsert_element + slides_set_notes + slides_compile_dataset
      const addSlideRes = agent.callTool('slides_add_page', {
        unitId: 'deck-q4',
        slideId: 'slide-kpi',
        title: '${meta.quarter} 核心经营指标',
        layoutId: 'titleAndContent',
        transition: { type: 'morph', durationMs: 700 },
      });
      expect(addSlideRes.isError).toBe(false);

      agent.callTool('slides_upsert_element', {
        unitId: 'deck-q4',
        slideId: 'slide-kpi',
        element: {
          id: 'el-kpi-callout',
          type: 'shape',
          morphName: '!!hero-kpi',
          x: 80,
          y: 160,
          width: 320,
          height: 110,
          text: '总营收：${kpi.revenue}',
        },
      });
      agent.callTool('slides_set_notes', {
        unitId: 'deck-q4',
        slideId: 'slide-kpi',
        speakerNotes: '重点汇报华东大区增长贡献。',
      });
      const compileRes = agent.callTool('slides_compile_dataset', {
        unitId: 'deck-q4',
        datasets: {
          meta: { quarter: '2026 Q4' },
          kpi: { revenue: '¥1,280 万' },
        },
      });
      expect(compileRes.isError).toBe(false);
      const updatedDeck = agent.getUnit<ISlideUnitData>('deck-q4')!.snapshot;
      expect(updatedDeck.slides['slide-kpi'].title).toBe('2026 Q4 核心经营指标');
      const heroShape = updatedDeck.slides['slide-kpi'].elements['el-kpi-callout'];
      expect(heroShape.type === 'shape' ? heroShape.text : '').toBe('总营收：¥1,280 万');
      expect(updatedDeck.slides['slide-kpi'].speakerNotes).toBe('重点汇报华东大区增长贡献。');

      // boards_import_mermaid + boards_export_mermaid + boards_upsert_elements
      const mmdRes = agent.callTool('boards_import_mermaid', {
        unitId: 'board-arch',
        replaceExisting: true,
        mermaid: 'flowchart LR\n  Client[端侧入口] --> Gateway[API 网关]\n  Gateway --> Core[多维表引擎]',
      });
      expect(mmdRes.isError).toBe(false);
      expect((mmdRes.structuredResult as { importedCount: number }).importedCount).toBeGreaterThanOrEqual(5);

      const exportMmdRes = agent.callTool('boards_export_mermaid', {
        unitId: 'board-arch',
        direction: 'LR',
      });
      expect(exportMmdRes.isError).toBe(false);
      expect((exportMmdRes.structuredResult as { mermaid: string }).mermaid).toContain('flowchart LR');

      // univer_find_api searches across bases, slides, and boards
      const morphCatalog = agent.callTool('univer_find_api', {
        query: 'morph slide',
        package: '@yudaocode/univer-slides',
      });
      expect((morphCatalog.structuredResult as { count: number }).count).toBeGreaterThanOrEqual(1);

      // Worktree draft commit + clean 3-way merge on Bases unit
      const wtCommit = agent.callTool('worktree_create_and_commit', {
        unitId: 'base-crm',
        worktreeId: 'wt-base-draft',
        baseRecordWrites: [
          {
            tableId,
            recordId: 'rec_draft_2',
            cells: { [primaryFieldId]: '华南智能制造二期', 预计签约额: 420000 },
          },
        ],
        markReady: true,
      });
      expect(wtCommit.isError).toBe(false);
      // Trunk does not yet contain rec_draft_2
      expect(agent.getUnit<IBaseUnitData>('base-crm')!.snapshot.tables[tableId].records.rec_draft_2).toBeUndefined();

      const wtMerge = agent.callTool('worktree_preview_and_merge', {
        worktreeId: 'wt-base-draft',
        merge: true,
      });
      expect(wtMerge.isError).toBe(false);
      expect((wtMerge.structuredResult as { merged: boolean }).merged).toBe(true);
      expect(
        agent.getUnit<IBaseUnitData>('base-crm')!.snapshot.tables[tableId].records.rec_draft_2
      ).toBeDefined();
    });
  });

  describe('2. Cross-Engine Live FEmbed (Bases, Slides, Boards ResourceRefs, Surfaces & Reactive Updates)', () => {
    it('supports #unit=...&type=bases|slides|boards ResourceRefs, slide-element/board-element surfaces, cross-unit formulas, and live updates', () => {
      const refBases = formatUnitResourceRef({ unitId: 'crm-2026', type: 'bases' });
      expect(refBases).toBe('#unit=crm-2026&type=bases');
      expect(parseUnitResourceRef(refBases)).toEqual({ unitId: 'crm-2026', type: 'bases' });

      const refSlides = formatUnitResourceRef({ unitId: 'q4-deck', type: 'slides' });
      expect(parseUnitResourceRef(refSlides)).toEqual({ unitId: 'q4-deck', type: 'slides' });

      const refBoards = formatUnitResourceRef({ unitId: 'arch-board', type: 'boards' });
      expect(parseUnitResourceRef(refBoards)).toEqual({ unitId: 'arch-board', type: 'boards' });

      const registry = createEmbedRegistry();
      const baseSnap = createDefaultBaseUnitData({ id: 'crm-base', name: '销售漏斗多维表' });
      const tid = baseSnap.activeTableId;
      const tbl = baseSnap.tables[tid];
      tbl.fieldOrder = ['fld_title', 'fld_amount'];
      tbl.primaryFieldId = 'fld_title';
      tbl.fields = {
        fld_title: { id: 'fld_title', name: '项目名称', type: 'text', isPrimary: true },
        fld_amount: { id: 'fld_amount', name: '合同金额', type: 'number' },
      };
      tbl.recordOrder = ['r1', 'r2'];
      tbl.records = {
        r1: {
          id: 'r1',
          cells: { fld_title: '项目甲', fld_amount: 300 },
          createdTime: '2026-12-01 10:00:00',
          lastModifiedTime: '2026-12-01 10:00:00',
        },
        r2: {
          id: 'r2',
          cells: { fld_title: '项目乙', fld_amount: 500 },
          createdTime: '2026-12-01 11:00:00',
          lastModifiedTime: '2026-12-01 11:00:00',
        },
      };
      tbl.views[tbl.activeViewId].hiddenFieldIds = [];
      tbl.views[tbl.activeViewId].filters = [];
      tbl.views[tbl.activeViewId].sorts = [];

      registry.registerUnit('crm-base', 'bases', baseSnap);

      // Cross-unit formula over a Base table range (Row 1 = headers, Rows 2..3 = r1, r2)
      expect(registry.evaluateCrossUnitFormula(`=SUM('[crm-base]${tbl.name}'!B2:B3)`)).toBe(800);

      // Attach FEmbed onto an active Boards host and embed the Base table onto 'board-element'
      const boardFacade = attachEmbedFacade(
        {
          getActiveBoard: () => ({ getId: () => 'workshop-board-1' }),
        },
        registry
      );

      const updateEvents: number[] = [];
      const embed = boardFacade.createEmbed({
        id: 'emb-board-base-1',
        resourceRef: '#unit=crm-base&type=bases',
        displayTarget: tbl.name,
        bounds: { left: 120, top: 80, width: 640, height: 360 },
        onUpdate: (ev) => updateEvents.push(ev.refreshCount),
      });

      expect(embed.host.surface).toBe('board-element');
      expect(embed.getPreview().elementCount).toBe(2);
      expect(embed.getPreview().grid).toEqual([
        ['项目名称', '合同金额'],
        ['项目甲', 300],
        ['项目乙', 500],
      ]);

      // Mutating the source Base snapshot reactively refreshes the Board embed preview!
      const nextBase = structuredClone(baseSnap);
      nextBase.tables[tid].recordOrder.push('r3');
      nextBase.tables[tid].records.r3 = {
        id: 'r3',
        cells: { fld_title: '项目丙', fld_amount: 700 },
        createdTime: '2026-12-02 09:00:00',
        lastModifiedTime: '2026-12-02 09:00:00',
      };
      registry.updateUnitSnapshot('crm-base', nextBase);

      expect(updateEvents).toEqual([1]);
      expect(embed.getPreview().elementCount).toBe(3);
      expect(registry.evaluateCrossUnitFormula(`=SUM('[crm-base]${tbl.name}'!B2:B4)`)).toBe(1500);

      // Also verify Boards table cross-unit formula resolution
      const boardWithTable = createDefaultBoardUnitData({ id: 'kpi-board', name: 'KPI看板' });
      const tblEl: IBoardTableElement = {
        id: 'tbl-board-1',
        type: 'table',
        title: 'BoardMetrics',
        x: 40,
        y: 40,
        width: 300,
        height: 120,
        headers: ['指标', '数值'],
        rows: [
          ['转化率', '40'],
          ['留存率', '85'],
        ],
        headerFill: '#eff6ff',
        borderColor: '#cbd5e1',
      };
      boardWithTable.elements[tblEl.id] = tblEl;
      boardWithTable.elementOrder.push(tblEl.id);
      registry.registerUnit('kpi-board', 'boards', boardWithTable);
      expect(registry.evaluateCrossUnitFormula("=AVG('[kpi-board]BoardMetrics'!B2:B3)")).toBe(62.5);
    });
  });

  describe('3. Visual & Relational Health Inspection Across Bases, Slides, and Boards', () => {
    it('audits Bases broken relations/formulas/required fields, Slides bounds/actions/overlaps, and Boards dangling connectors/mindmaps', () => {
      // 1. Healthy defaults pass cleanly
      expect(inspectUnitVisualHealth('bases', createDefaultBaseUnitData()).healthy).toBe(true);
      expect(inspectUnitVisualHealth('slides', createDefaultSlideUnitData()).healthy).toBe(true);
      expect(inspectUnitVisualHealth('boards', createDefaultBoardUnitData()).healthy).toBe(true);

      // 2. Bases with broken link target, unknown formula field reference, and empty required cell
      const brokenBase = createDefaultBaseUnitData({ id: 'b-broken' });
      const bTable = brokenBase.tables[brokenBase.activeTableId];
      bTable.fields.fld_req = {
        id: 'fld_req',
        name: '客户编码',
        type: 'text',
        required: true,
      };
      bTable.fields.fld_bad_link = {
        id: 'fld_bad_link',
        name: '失效关联',
        type: 'link',
        config: { linkedTableId: 'tbl_non_existent' },
      };
      bTable.fields.fld_bad_formula = {
        id: 'fld_bad_formula',
        name: '异常公式',
        type: 'formula',
        config: { formula: '{不存在字段} * 2' },
      };
      bTable.fieldOrder.push('fld_req', 'fld_bad_link', 'fld_bad_formula');

      const baseReport = inspectUnitVisualHealth('bases', brokenBase);
      expect(baseReport.healthy).toBe(false);
      const baseCodes = baseReport.issues.map((i) => i.code);
      expect(baseCodes).toEqual(
        expect.arrayContaining([
          'BROKEN_RELATIONAL_REF',
          'FORMULA_ERROR',
          'EMPTY_REQUIRED_FIELD',
        ])
      );

      // 3. Slides with out-of-bounds element, broken slide action target, unexpanded token, and overlap
      const brokenDeck = createDefaultSlideUnitData({ id: 's-broken' });
      const firstSlideId = brokenDeck.slideOrder[0];
      const slide = brokenDeck.slides[firstSlideId];
      slide.elements['el-oob'] = {
        id: 'el-oob',
        type: 'text',
        x: 820,
        y: 480,
        width: 260,
        height: 100,
        text: '待编译 ${unexpanded.token}',
        fontSize: 6,
        action: { trigger: 'click', type: 'slide', targetSlideId: 'missing-slide-99' },
      };
      slide.elements['el-overlap-a'] = {
        id: 'el-overlap-a',
        type: 'text',
        x: 100,
        y: 100,
        width: 220,
        height: 80,
        text: '文本框 A',
        fontSize: 16,
      };
      slide.elements['el-overlap-b'] = {
        id: 'el-overlap-b',
        type: 'text',
        x: 140,
        y: 120,
        width: 220,
        height: 80,
        text: '文本框 B',
        fontSize: 16,
      };
      slide.elementOrder.push('el-oob', 'el-overlap-a', 'el-overlap-b');

      const slideReport = inspectUnitVisualHealth('slides', brokenDeck);
      expect(slideReport.healthy).toBe(false);
      expect(slideReport.issues.map((i) => i.code)).toEqual(
        expect.arrayContaining([
          'OUT_OF_PAGE_BOUNDS',
          'BROKEN_RELATIONAL_REF',
          'TINY_FONT_SIZE',
          'UNEXPANDED_PLACEHOLDER',
          'OVERLAPPING_ELEMENTS',
        ])
      );

      // 4. Boards with dangling connector & overlapping mindmap nodes -> resolved after layout
      const brokenBoard = createDefaultBoardUnitData({ id: 'bd-broken' });
      brokenBoard.elements = {};
      brokenBoard.elementOrder = [];
      const rootNode = createDefaultBoardElement('mindmap', {
        id: 'mm-root',
        x: 200,
        y: 200,
        text: '中心主题',
      }) as IBoardMindmapElement;
      const childNode = createDefaultBoardElement('mindmap', {
        id: 'mm-child',
        x: 210,
        y: 205,
        parentId: 'mm-root',
        text: '重叠子节点',
      }) as IBoardMindmapElement;
      const danglingConn: IBoardConnectorElement = {
        id: 'conn-bad',
        type: 'connector',
        x: 0,
        y: 0,
        width: 100,
        height: 100,
        routeType: 'orthogonal',
        from: { elementId: 'mm-root', port: 'right' },
        to: { elementId: 'ghost-node-404', port: 'left' },
        stroke: '#64748b',
        strokeWidth: 2,
        dashed: false,
        startMarker: 'none',
        endMarker: 'arrow',
      };
      brokenBoard.elements = {
        'mm-root': rootNode,
        'mm-child': childNode,
        'conn-bad': danglingConn,
      };
      brokenBoard.elementOrder = ['mm-root', 'mm-child', 'conn-bad'];

      const boardReport = inspectUnitVisualHealth('boards', brokenBoard);
      expect(boardReport.healthy).toBe(false);
      expect(boardReport.issues.map((i) => i.code)).toEqual(
        expect.arrayContaining(['DANGLING_CONNECTOR_REF', 'OVERLAPPING_ELEMENTS'])
      );

      // Fix dangling connector and auto-layout mindmap -> healthy!
      delete brokenBoard.elements['conn-bad'];
      brokenBoard.elementOrder = ['mm-root', 'mm-child'];
      brokenBoard.elements = layoutBoardMindmap(brokenBoard.elements);
      expect(inspectUnitVisualHealth('boards', brokenBoard).healthy).toBe(true);
    });
  });
});
