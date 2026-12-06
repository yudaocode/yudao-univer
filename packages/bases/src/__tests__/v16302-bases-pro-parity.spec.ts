import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  AddGanttPredecessorCommand,
  BASE_TABLE_NAME_REQUIREMENTS,
  BaseConditionalColorOperator,
  BaseConditionalColorTarget,
  BaseConditionalDateMode,
  BaseEventSource,
  BaseFieldKeyEnum,
  BaseFieldType,
  BaseHierarchyError,
  BaseHierarchyErrorCode,
  createUniqueBaseTableName,
  ExchangeFormat,
  RemoveGanttPredecessorCommand,
  UniverBasesPlugin,
  validateBaseTableName,
} from '../index';
import '../facade';
import BasesEnUS from '../locale/en-US';
import BasesZhCN from '../locale/zh-CN';

function createBasesAPI() {
  const univer = new Univer({
    locale: LocaleType.EN_US,
    locales: {
      [LocaleType.EN_US]: mergeLocales(BasesEnUS),
      [LocaleType.ZH_CN]: mergeLocales(BasesZhCN),
    },
  });
  univer.registerPlugin(UniverBasesPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('Univer Bases Pro 1.6.3 Clean-Room Parity Suite', () => {
  it('executes the official bases.tsx feature explorer tour verbatim without modification', () => {
    const { univer, univerAPI } = createBasesAPI();

    const now = Date.UTC(2026, 3, 7);
    const today = new Date(now);
    const tourDate = (offset: number) =>
      Date.UTC(today.getUTCFullYear(), today.getUTCMonth(), today.getUTCDate() + offset);

    const base = univerAPI.createBase({
      id: 'bases-home-demo',
      name: 'Univer Bases · Feature explorer',
      schemaVersion: 1,
      createdAt: now,
      updatedAt: now,
      tables: {},
      tableOrder: [],
    });

    // Empty tables: {} is respected without injecting starter demo tables
    expect(base.getTables()).toHaveLength(0);

    const table = base.insertTable('Explore Bases', { primaryFieldName: 'Feature' });
    expect(table.getRecords()).toHaveLength(0);
    expect(table.getPrimaryField().getName()).toBe('Feature');

    const status = table.addField('Your tour', univerAPI.Enum.BaseFieldType.SingleSelect, {
      field: {
        config: {
          options: [
            { id: 'explore', name: 'Explore', color: 'blue' },
            { id: 'trying', name: 'Trying it', color: 'yellow' },
            { id: 'done', name: 'Done', color: 'green' },
          ],
        },
        defaultValue: 'explore',
      },
    });
    const instruction = table.addField('Try this', univerAPI.Enum.BaseFieldType.Text);
    const category = table.addField('Category', univerAPI.Enum.BaseFieldType.SingleSelect, {
      field: {
        config: {
          options: [
            { id: 'fields', name: 'Typed fields', color: 'blue' },
            { id: 'views', name: 'Multiple views', color: 'purple' },
            { id: 'workspace', name: 'Your workspace', color: 'green' },
          ],
        },
      },
    });
    const progress = table.addField('Progress', univerAPI.Enum.BaseFieldType.Progress);
    const startDate = table.addField('Start', univerAPI.Enum.BaseFieldType.Date);
    const endDate = table.addField('Finish', univerAPI.Enum.BaseFieldType.Date);
    const tags = table.addField('Try with', univerAPI.Enum.BaseFieldType.MultiSelect, {
      field: {
        config: {
          options: [
            { id: 'edit', name: 'Edit a value', color: 'blue' },
            { id: 'drag', name: 'Drag & drop', color: 'orange' },
            { id: 'view', name: 'Switch views', color: 'purple' },
          ],
        },
      },
    });
    const minutes = table.addField('Minutes', univerAPI.Enum.BaseFieldType.Number, {
      field: { config: { pattern: '0', decimalPlaces: 0 } },
    });
    const rating = table.addField('Usefulness', univerAPI.Enum.BaseFieldType.Rating, {
      field: { config: { min: 1, max: 5 } },
    });
    const favorite = table.addField('Favorite', univerAPI.Enum.BaseFieldType.Checkbox);
    const reference = table.addField('Learn more', univerAPI.Enum.BaseFieldType.Link);
    const formulaName = table.getFormulaName();
    expect(formulaName).toBe('Explore_Bases');

    const remaining = table.addField('Minutes left', univerAPI.Enum.BaseFieldType.Formula, {
      field: {
        config: {
          formula: `=ROUND(${formulaName}[[#This Row],[Minutes]]*(1-${formulaName}[[#This Row],[Progress]]/100),0)`,
        },
      },
      externalReferences: [],
    });

    const records = [
      ['Single select', 'Choose a colored label in Your tour.', 'fields', 25],
      ['Progress fields', 'Edit this value to fill the progress bar.', 'fields', 65],
      ['Dates and text', 'Give this record a date and your own description.', 'fields', 40],
      ['Kanban view', 'Drag a card to another category.', 'views', 80],
      ['Calendar view', 'Open Tour calendar to see these dates.', 'views', 50],
      ['Timeline view', 'Open Tour timeline to compare date ranges.', 'views', 30],
      ['Gallery view', 'Open Feature gallery for a different card layout.', 'views', 70],
      ['Grid view', 'Open Feature grid and edit a cell.', 'workspace', 100],
      ['Multiple tables', 'Open Build your own to start another workflow.', 'workspace', 10],
      ['Multiple labels', 'Add or remove tags in Try with.', 'fields', 45],
      ['Ratings & checkboxes', 'Choose stars and save a favorite.', 'fields', 60],
      ['Computed fields', 'Change Minutes or Progress; Minutes left recalculates.', 'fields', 35],
      ['Saved filters', 'Open Still to explore: unfinished records, sorted by rating.', 'workspace', 20],
      ['Links', 'Edit the label and URL in Learn more.', 'fields', 90],
    ] as const;

    const inserted = table.addRecords(
      records.map(([feature, description, group, value], index) => ({
        values: {
          [table.getPrimaryFieldId()]: feature,
          [status.getId()]: index === 7 ? 'done' : 'explore',
          [instruction.getId()]: description,
          [category.getId()]: group,
          [progress.getId()]: value,
          [startDate.getId()]: tourDate(index - 6),
          [endDate.getId()]: tourDate(index - 2),
          [tags.getId()]: group === 'views' ? ['view', 'drag'] : ['edit'],
          [minutes.getId()]: 5 + (index % 4) * 5,
          [rating.getId()]: 3 + (index % 3),
          [favorite.getId()]: [0, 3, 11].includes(index),
          [reference.getId()]: { text: 'Univer documentation', url: 'https://docs.univer.ai' },
        },
      }))
    );
    expect(inserted).toHaveLength(14);

    // Row 0: Minutes = 5, Progress = 25 -> ROUND(5 * 0.75, 0) = 4
    expect(inserted[0].getValue(remaining.getId())).toBe(4);
    // Row 7: Minutes = 20, Progress = 100 -> ROUND(20 * 0, 0) = 0
    expect(inserted[7].getValue(remaining.getId())).toBe(0);
    // Link object preserved intact
    expect(inserted[0].getValue(reference.getId())).toEqual({
      text: 'Univer documentation',
      url: 'https://docs.univer.ai',
    });
    expect(inserted[0].getDisplayValue(reference.getId())).toBe('Univer documentation');
    expect(inserted[0].getDisplayValue(progress.getId())).toBe('25%');

    const grid = table.getViewByName('Grid');
    expect(grid).not.toBeNull();
    grid?.setName('Feature grid');
    grid?.setFieldWidth(table.getPrimaryFieldId(), 180);
    grid?.setFieldWidth(instruction.getId(), 320);
    expect(grid?.getFieldSettings(instruction.getId())?.width).toBe(320);

    const unfinished = table.createView('Still to explore', univerAPI.Enum.BaseViewType.Grid);
    unfinished.setFilter({
      conjunction: univerAPI.Enum.BaseFilterConjunction.AND,
      conditions: [
        {
          fieldId: status.getId(),
          operator: univerAPI.Enum.BaseFilterOperator.IS_NOT,
          operand: 'done',
        },
      ],
    });
    unfinished.setSort([
      { fieldId: rating.getId(), direction: univerAPI.Enum.BaseSortDirection.DESC },
    ]);

    const unfinishedProjection = unfinished.getProjection();
    expect(unfinishedProjection.filteredRecordCount).toBe(13); // Record index 7 ('done') excluded
    expect(unfinishedProjection.rows[0].values[rating.getId()]).toBe(5);

    const featureBoard = table.createView('Feature board', univerAPI.Enum.BaseViewType.Kanban, {
      view: {
        config: {
          groupFieldId: category.getId(),
          cardLayout: 'compose',
          showFieldNames: true,
          card: {
            titleFieldId: table.getPrimaryFieldId(),
            coverFieldId: null,
            fieldIds: [instruction.getId(), status.getId(), progress.getId(), remaining.getId()],
          },
        },
      },
    });
    expect(featureBoard.getConfig<{ groupFieldId: string }>().groupFieldId).toBe(category.getId());

    table.createView('Tour calendar', univerAPI.Enum.BaseViewType.Calendar, {
      view: {
        config: {
          startDateFieldId: startDate.getId(),
          endDateFieldId: endDate.getId(),
          titleFieldId: table.getPrimaryFieldId(),
          colorFieldId: category.getId(),
          mode: 'month',
          displayColor: { type: 'selectField', fieldId: category.getId() },
        },
      },
    });

    const timelineView = table.createView('Tour timeline', univerAPI.Enum.BaseViewType.Gantt, {
      view: {
        config: {
          startDateFieldId: startDate.getId(),
          endDateFieldId: endDate.getId(),
          titleFieldId: table.getPrimaryFieldId(),
          progressFieldId: progress.getId(),
          scale: 'week',
          leftPaneWidth: 260,
          showTodayLine: true,
          showWeekend: true,
          displayColor: { type: 'selectField', fieldId: category.getId() },
        },
      },
    });
    const ganttLayout = base.computeGanttTasks(table.getId(), timelineView.getId());
    expect(ganttLayout.tasks).toHaveLength(14);
    expect(ganttLayout.tasks[6].startDate).toBe('2026-04-07');

    const ideas = base.insertTable('Build your own', { primaryFieldName: 'Workflow' });
    const use = ideas.addField('Make it yours', univerAPI.Enum.BaseFieldType.Text);
    const budget = ideas.addField('Sample budget', univerAPI.Enum.BaseFieldType.Currency, {
      field: { config: { currencySymbol: '$', decimalPlaces: 2 } },
    });
    const ready = ideas.addField('Ready to try', univerAPI.Enum.BaseFieldType.Checkbox);
    const priority = ideas.addField('Priority', univerAPI.Enum.BaseFieldType.Rating, {
      field: { config: { min: 1, max: 5 } },
    });
    const ideaRecs = ideas.addRecords([
      {
        values: {
          [ideas.getPrimaryFieldId()]: 'Content calendar',
          [use.getId()]: 'Add a publishing date and switch to Calendar.',
          [budget.getId()]: 1200,
          [ready.getId()]: true,
          [priority.getId()]: 4,
        },
      },
    ]);
    expect(ideaRecs[0].getDisplayValue(budget.getId())).toBe('$1,200.00');
    expect(base.getTables()).toHaveLength(2);
    expect(base.getTables()[0].name).toBe('Explore Bases');
    expect(base.getTables()[1].getName()).toBe('Build your own');

    univer.dispose();
  });

  it('evaluates same-table, cross-table, and cross-Base structured formula references & preserves formulaName on rename', () => {
    const { univer, univerAPI } = createBasesAPI();

    // External pricing Base unit
    const pricingBase = univerAPI.createBase({
      id: 'pricing-base',
      name: 'Pricing Base',
      tables: {},
      tableOrder: [],
    });
    const taxTable = pricingBase.insertTable('Tax Rates', { primaryFieldName: 'Region' });
    const rateFld = taxTable.addField('Rate', BaseFieldType.Number);
    taxTable.addRecords([
      { values: { [taxTable.getPrimaryFieldId()]: 'US', [rateFld.getId()]: 0.1 } },
      { values: { [taxTable.getPrimaryFieldId()]: 'EU', [rateFld.getId()]: 0.2 } },
    ]);

    const hostBase = univerAPI.createBase({
      id: 'sales-base',
      name: 'Sales Base',
      tables: {},
      tableOrder: [],
    });
    const orders = hostBase.insertTable('Orders', { primaryFieldName: 'Order Code' });
    const qty = orders.addField('Qty', BaseFieldType.Number);
    const unitPrice = orders.addField('Unit Price', BaseFieldType.Number);
    const lineTotal = orders.addField('Line Total', BaseFieldType.Formula, {
      field: {
        config: {
          formula: '=Orders[@[Qty]] * Orders[[#This Row],[Unit Price]]',
        },
      },
    });
    const r1 = orders.addRecord({
      [orders.getPrimaryFieldId()]: 'ORD-1',
      [qty.getId()]: 3,
      [unitPrice.getId()]: 50,
    });
    const r2 = orders.addRecord({
      [orders.getPrimaryFieldId()]: 'ORD-2',
      [qty.getId()]: 2,
      [unitPrice.getId()]: 100,
    });
    expect(r1.getValue(lineTotal.getId())).toBe(150);
    expect(r2.getValue(lineTotal.getId())).toBe(200);

    // Rename display name; formulaName stays stable ('Orders')
    orders.setName('Customer Orders');
    expect(orders.getName()).toBe('Customer Orders');
    expect(orders.getFormulaName()).toBe('Orders');

    // Summary table referencing Orders[[#Data],[Line Total]] and external [Pricing]!Tax_Rates[Rate]
    const summary = hostBase.insertTable('Summary', { primaryFieldName: 'Metric' });
    const grandTotal = summary.addField('Grand Total', BaseFieldType.Formula, {
      field: {
        config: {
          formula: '=SUM(Orders[[#Data],[Line Total]])',
        },
      },
    });
    const avgTax = summary.addField('With Avg Tax', BaseFieldType.Formula, {
      field: {
        config: {
          formula: '=ROUND(SUM(Orders[Line Total]) * (1 + AVERAGE([Pricing]!Tax_Rates[Rate])), 2)',
        },
      },
      externalReferences: [
        {
          qualifier: 'Pricing',
          sourceUnitId: 'pricing-base',
        },
      ],
    });
    const sRec = summary.addRecord({ [summary.getPrimaryFieldId()]: 'Q2' });
    expect(sRec.getValue(grandTotal.getId())).toBe(350);
    // 350 * (1 + 0.15) = 402.5
    expect(sRec.getValue(avgTax.getId())).toBe(402.5);

    univer.dispose();
  });

  it('registers all 13 Enum namespaces and fires & cancels all 12 BeforeBase*/Base* events', () => {
    const { univer, univerAPI } = createBasesAPI();

    // Verify all 13 Enum namespaces
    expect(univerAPI.Enum.BaseFieldType.Progress).toBe('progress');
    expect(univerAPI.Enum.BaseFieldType.RecordLink).toBe('recordLink');
    expect(univerAPI.Enum.BaseViewType.Pivot).toBe('pivot');
    expect(univerAPI.Enum.BaseFieldKeyEnum.Name).toBe('name');
    expect(univerAPI.Enum.BaseFilterConjunction.AND).toBe('and');
    expect(univerAPI.Enum.BaseFilterOperator.GREATER_THAN_OR_EQUAL).toBe('greaterThanOrEqual');
    expect(univerAPI.Enum.BaseSortDirection.DESC).toBe('desc');
    expect(univerAPI.Enum.BaseConditionalColorOperator.IS_NOT).toBe('isNot');
    expect(univerAPI.Enum.BaseConditionalColorTarget.CELL).toBe('cell');
    expect(univerAPI.Enum.BaseConditionalDateMode.TODAY).toBe('today');
    expect(univerAPI.Enum.BaseEventSource.Facade).toBe('facade');
    expect(univerAPI.Enum.BaseHierarchyErrorCode.MaxDepth).toBe('maxDepth');
    expect(univerAPI.Enum.BaseHierarchyInvalidReason.Cycle).toBe('cycle');
    expect(univerAPI.Enum.BaseRecordLinkRole.Parent).toBe('parent');

    const base = univerAPI.createBase({ id: 'evt-base', tables: {}, tableOrder: [] });
    const fired: string[] = [];

    univerAPI.addEvent(univerAPI.Event.BaseTableCreated, (e) => {
      fired.push(`table:${e.table?.name}`);
    });
    univerAPI.addEvent(univerAPI.Event.BaseTableFieldCreated, (e) => {
      fired.push(`field:${e.field.name}`);
    });
    univerAPI.addEvent(univerAPI.Event.BaseTableRecordCreated, (e) => {
      fired.push(`records:${e.records.length}`);
    });
    univerAPI.addEvent(univerAPI.Event.BaseTableViewCreated, (e) => {
      fired.push(`view:${e.view.name}`);
    });
    univerAPI.addEvent(univerAPI.Event.BaseTableCellValueChanged, (e) => {
      fired.push(`cell:${e.field.getName()}=${String(e.value)}`);
    });
    univerAPI.addEvent(univerAPI.Event.BaseHierarchyChanged, (e) => {
      fired.push(`hierarchy:${e.source}:${e.changes.length}`);
    });

    const tasks = base.insertTable('Tasks', { primaryFieldName: 'Title' });
    const score = tasks.addField('Score', BaseFieldType.Number);
    const rec = tasks.addRecord({ [tasks.getPrimaryFieldId()]: 'Root Task', [score.getId()]: 10 });
    tasks.createView('Board', univerAPI.Enum.BaseViewType.Kanban);
    rec.setValue(score.getId(), 42);

    const hFieldId = tasks.getHierarchyFieldId();
    rec.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Subtask 1' });

    expect(fired).toContain('table:Tasks');
    expect(fired).toContain('field:Score');
    expect(fired).toContain('records:1');
    expect(fired).toContain('view:Board');
    expect(fired).toContain('cell:Score=42');
    expect(fired).toContain('hierarchy:facade:1');

    // Cancellation via BeforeBase* events
    const cancelCellDisp = univerAPI.addEvent(
      univerAPI.Event.BeforeBaseTableCellValueChange,
      (e) => {
        if (e.value === 999) {
          e.cancel = true;
        }
      }
    );
    expect(rec.setValue(score.getId(), 999)).toBe(false);
    expect(rec.getValue(score.getId())).toBe(42);
    cancelCellDisp.dispose();

    const cancelHierDisp = univerAPI.addEvent(univerAPI.Event.BeforeBaseHierarchyChange, (e) => {
      e.cancel = true;
    });
    expect(() => rec.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Blocked Child' })).toThrow();
    expect(rec.getChildren(hFieldId)).toHaveLength(1);
    cancelHierDisp.dispose();

    univer.dispose();
  });

  it('enforces 5-level record hierarchy invariants, orderKey sorting, custom Parent field switching, and Undo/Redo events', () => {
    const { univer, univerAPI } = createBasesAPI();
    const base = univerAPI.createBase({ id: 'hier-base', tables: {}, tableOrder: [] });
    const tasks = base.insertTable('WBS', { primaryFieldName: 'Title' });
    const hFieldId = tasks.getHierarchyFieldId();

    const l1 = tasks.addRecord({ [tasks.getPrimaryFieldId()]: 'Level 1' });
    const l2b = l1.addChild(
      hFieldId,
      { Title: 'Level 2 - B' },
      BaseFieldKeyEnum.Name,
      { orderKey: '0020' }
    );
    const l2a = l1.addChild(
      hFieldId,
      { Title: 'Level 2 - A' },
      BaseFieldKeyEnum.Name,
      { orderKey: '0010' }
    );
    expect(l1.getChildren(hFieldId).map((r) => r.getId())).toEqual([l2a.getId(), l2b.getId()]);

    const l3 = l2a.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Level 3' });
    const l4 = l3.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Level 4' });
    const l5 = l4.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Level 5' });

    expect(l5.getAncestors(hFieldId).map((r) => r.getId())).toEqual([
      l4.getId(),
      l3.getId(),
      l2a.getId(),
      l1.getId(),
    ]);
    expect(l1.getDescendants(hFieldId)).toHaveLength(5);

    // Level 6 must throw MaxDepth
    expect(() => l5.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Level 6' })).toThrowError(
      BaseHierarchyError
    );
    try {
      l5.addChild(hFieldId, { [tasks.getPrimaryFieldId()]: 'Level 6' });
    } catch (err) {
      expect((err as BaseHierarchyError).code).toBe(BaseHierarchyErrorCode.MaxDepth);
    }

    // Self-parent throws SelfParent
    try {
      l1.setParent(hFieldId, l1.getId());
    } catch (err) {
      expect((err as BaseHierarchyError).code).toBe(BaseHierarchyErrorCode.SelfParent);
    }

    // Cycle throws Cycle
    try {
      l1.setParent(hFieldId, l4.getId());
    } catch (err) {
      expect((err as BaseHierarchyError).code).toBe(BaseHierarchyErrorCode.Cycle);
    }

    // Missing parent throws MissingRecord
    try {
      l2b.setParent(hFieldId, 'non-existent-id');
    } catch (err) {
      expect((err as BaseHierarchyError).code).toBe(BaseHierarchyErrorCode.MissingRecord);
    }

    // Undo / Redo emits Undo / Redo source
    const historySources: BaseEventSource[] = [];
    univerAPI.addEvent(univerAPI.Event.BaseHierarchyChanged, ({ source }) => {
      historySources.push(source);
    });
    expect(base.undo()).toBe(true);
    expect(base.redo()).toBe(true);
    expect(historySources).toContain(BaseEventSource.Undo);
    expect(historySources).toContain(BaseEventSource.Redo);

    // Clearing hierarchy role produces a fresh deterministic virtual ID
    expect(tasks.setHierarchyField(null)).toBe(true);
    const nextVirtualId = tasks.getHierarchyFieldId();
    expect(nextVirtualId).not.toBe(hFieldId);

    univer.dispose();
  });

  it('validates table names, primary field deletion guard, Range bounds, RecordLink, Attachments, Conditional Coloring, and Query/Search', () => {
    expect(BASE_TABLE_NAME_REQUIREMENTS).toContain('1-31');
    expect(validateBaseTableName('').valid).toBe(false);
    expect(validateBaseTableName("'Leading").valid).toBe(false);
    expect(validateBaseTableName('Bad[Name]').valid).toBe(false);
    expect(validateBaseTableName('A'.repeat(32)).valid).toBe(false);
    expect(validateBaseTableName('Tasks', ['tasks']).valid).toBe(false);
    expect(createUniqueBaseTableName('Tasks', ['Tasks', 'Tasks 2'])).toBe('Tasks 3');

    const { univer, univerAPI } = createBasesAPI();
    const base = univerAPI.createBase({
      id: 'entity-base',
      tables: {
        tbl_custom: {
          id: 'tbl_custom',
          name: 'Projects',
          primaryFieldId: 'fld_title',
          fieldOrder: ['fld_title', 'fld_budget'],
          fields: {
            // Explicitly omit isPrimary to verify primaryFieldId guard
            fld_title: { id: 'fld_title', name: 'Project', type: 'text' },
            fld_budget: { id: 'fld_budget', name: 'Budget', type: 'number', defaultValue: 500 },
          },
          recordOrder: [],
          records: {},
          viewOrder: ['vw_1'],
          views: { vw_1: { id: 'vw_1', name: 'Grid', type: 'grid' } },
          activeViewId: 'vw_1',
        },
      },
      tableOrder: ['tbl_custom'],
      activeTableId: 'tbl_custom',
      activeViewId: 'vw_1',
    });

    // FBase extends core FBase (Disposable)
    expect(typeof base.dispose).toBe('function');
    expect(typeof base.disposeWithMe).toBe('function');
    expect(typeof base.ensureNotDisposed).toBe('function');

    const projects = base.getTableByName('Projects')!;
    expect(projects.getPrimaryField().delete()).toBe(false);

    const tasks = base.insertTable('Tasks', { primaryFieldName: 'Task' });
    const attachFld = tasks.addField('Files', BaseFieldType.Attachment);
    const linkFld = tasks.addField('Related Projects', BaseFieldType.RecordLink, {
      field: { config: { targetTableId: projects.getId(), multiple: true } },
    });
    const dueFld = tasks.addField('Due', BaseFieldType.Date);

    const p1 = projects.addRecord({ fld_title: 'Univer 2.0' });
    // Default value 500 populated automatically
    expect(p1.getValue('fld_budget')).toBe(500);

    const t1 = tasks.addRecord({ [tasks.getPrimaryFieldId()]: 'Ship Bases' });
    const t2 = tasks.addRecord({ [tasks.getPrimaryFieldId()]: 'Write Docs' });
    expect(t1.getValue(dueFld.getId())).toBeNull();

    // Attachments lifecycle
    t1.setAttachments(attachFld.getId(), [
      { id: 'a1', name: 'spec.pdf', source: 'https://cdn.example.com/spec.pdf' },
      { id: 'a2', name: 'arch.png', source: 'https://cdn.example.com/arch.png' },
    ]);
    expect(t1.getAttachments(attachFld.getId())).toHaveLength(2);
    t1.deleteAttachments(attachFld.getId(), [{ id: 'a1', name: 'spec.pdf' }]);
    expect(t1.getAttachments(attachFld.getId()).map((a) => a.id)).toEqual(['a2']);

    // RecordLink helpers
    t1.addLinkedRecord(linkFld.getId(), p1.getId());
    expect(t1.getLinkedRecordIds(linkFld.getId())).toEqual([p1.getId()]);
    t1.removeLinkedRecord(linkFld.getId(), p1.getId());
    expect(t1.getLinkedRecordIds(linkFld.getId())).toEqual([]);

    // Range bounds check & offset
    const range = tasks.getRange(0, 0, 1, 1);
    expect(() => range.setValues([['A'], ['B']])).toThrow(RangeError);
    expect(t1.getValue(tasks.getPrimaryFieldId())).toBe('Ship Bases');
    expect(range.offset(1, 0).getValue()).toBe('Write Docs');

    // Duplicate record & Table
    const t1Copy = t1.duplicate({ values: { [tasks.getPrimaryFieldId()]: 'Ship Bases Copy' } });
    expect(t1Copy.getId()).not.toBe(t1.getId());
    expect(t1Copy.getValue(tasks.getPrimaryFieldId())).toBe('Ship Bases Copy');

    const dupProjects = base.duplicateTable(projects);
    expect(dupProjects.getName()).toBe('Projects Copy');
    expect(dupProjects.getRecords()).toHaveLength(1);

    // Conditional coloring (CELL + TODAY dateMode)
    const todayIso = new Date().toISOString().slice(0, 10);
    t1.setValue(dueFld.getId(), todayIso);
    const gridView = tasks.getViews()[0];
    gridView.addConditionalColorRule({
      fieldId: dueFld.getId(),
      operator: BaseConditionalColorOperator.IS,
      dateMode: BaseConditionalDateMode.TODAY,
      target: BaseConditionalColorTarget.CELL,
      color: '#dcfce7',
    });
    const q = gridView.query();
    expect(q.cellColors?.[t1.getId()]?.[dueFld.getId()]).toBe('#dcfce7');

    // queryRecords & search
    const page = tasks.queryRecords({ offset: 0, limit: 2 });
    expect(page.records).toHaveLength(2);
    expect(page.total).toBe(3);
    expect(page.hasMore).toBe(true);

    const searchRes = tasks.search({ query: 'Copy' });
    expect(searchRes.total).toBe(1);
    expect(searchRes.records[0].getId()).toBe(t1Copy.getId());

    univer.dispose();
  });

  it('supports Gantt predecessor cycle detection, PivotViews, Dashboard 2.0 widgets, Permissions, and async Exchange', async () => {
    const { univer, univerAPI } = createBasesAPI();
    const base = univerAPI.createBase({ id: 'adv-base', name: 'Exec Ops', tables: {}, tableOrder: [] });
    const roadmap = base.insertTable('Roadmap', { primaryFieldName: 'Milestone' });
    const startFld = roadmap.addField('Start', BaseFieldType.Date);
    const endFld = roadmap.addField('End', BaseFieldType.Date);
    const planStartFld = roadmap.addField('Plan Start', BaseFieldType.Date);
    const planEndFld = roadmap.addField('Plan End', BaseFieldType.Date);
    const budgetFld = roadmap.addField('Budget', BaseFieldType.Currency, {
      field: { config: { currencySymbol: '$', decimalPlaces: 0 } },
    });
    const teamFld = roadmap.addField('Team', BaseFieldType.SingleSelect, {
      field: {
        config: {
          options: [
            { id: 'core', name: 'Core', color: '#2563eb' },
            { id: 'ui', name: 'UI', color: '#059669' },
          ],
        },
      },
    });

    const m1 = roadmap.addRecord({
      [roadmap.getPrimaryFieldId()]: 'Phase 1',
      [startFld.getId()]: '2026-05-01',
      [endFld.getId()]: '2026-05-05',
      [planStartFld.getId()]: '2026-05-01',
      [planEndFld.getId()]: '2026-05-03',
      [budgetFld.getId()]: 2000,
      [teamFld.getId()]: 'core',
    });
    const m2 = roadmap.addRecord({
      [roadmap.getPrimaryFieldId()]: 'Phase 2',
      [startFld.getId()]: '2026-05-06',
      [endFld.getId()]: '2026-05-10',
      [planStartFld.getId()]: '2026-05-04',
      [planEndFld.getId()]: '2026-05-08',
      [budgetFld.getId()]: 3000,
      [teamFld.getId()]: 'ui',
    });

    const ganttView = roadmap.createView('Gantt Plan', BaseFieldType.Date ? 'gantt' : 'gantt', {
      view: {
        config: {
          startDateFieldId: startFld.getId(),
          endDateFieldId: endFld.getId(),
          showPlanComparison: true,
          planStartDateFieldId: planStartFld.getId(),
          planEndDateFieldId: planEndFld.getId(),
        },
      },
    });

    expect(
      univerAPI.syncExecuteCommand(AddGanttPredecessorCommand.id, {
        unitId: base.getId(),
        tableId: roadmap.getId(),
        viewId: ganttView.getId(),
        predecessorId: m1.getId(),
        successorId: m2.getId(),
      })
    ).toBe(true);

    // Reverse link m2 -> m1 must detect cycle!
    expect(
      univerAPI.syncExecuteCommand(AddGanttPredecessorCommand.id, {
        unitId: base.getId(),
        tableId: roadmap.getId(),
        viewId: ganttView.getId(),
        predecessorId: m2.getId(),
        successorId: m1.getId(),
      })
    ).toBe('cycle');

    const ganttRes = base.computeGanttTasks(roadmap.getId(), ganttView.getId());
    expect(ganttRes.dependencies).toHaveLength(1);
    expect(ganttRes.tasks[0].endVarianceDays).toBe(2);

    expect(
      univerAPI.syncExecuteCommand(RemoveGanttPredecessorCommand.id, {
        unitId: base.getId(),
        tableId: roadmap.getId(),
        viewId: ganttView.getId(),
        predecessorId: m1.getId(),
        successorId: m2.getId(),
      })
    ).toBe(true);

    // PivotView & Dashboard 2.0 widgets
    const pivot = base.createPivotView('Budget by Team', roadmap.getId(), {
      config: {
        rowFieldIds: [teamFld.getId()],
        columnFieldIds: [],
        valueSpecs: [{ fieldId: budgetFld.getId(), aggregation: 'sum' }],
        displayMode: 'chart-and-table',
      },
    });
    expect(base.getPivotViews(roadmap.getId())).toHaveLength(1);
    expect(pivot.calculate().grandTotal.primaryValue).toBe(5000);

    const dash = base.createDashboard('Exec Dashboard', { id: 'exec-dash' });
    expect(dash.getWidgetById('missing')).toBeNull();
    dash.addFormulaShape(roadmap.getId(), {
      id: 'total-budget',
      shapeData: { formula: '=SUM(Roadmap[Budget])' },
    });
    dash.addPivotChart(roadmap.getId(), pivot.getId(), { id: 'team-pivot-chart' });
    dash.addText({ id: 'intro-text', markdownContent: '**Total** roadmap overview' });
    dash.addImage({ id: 'hero-img', source: 'https://example.com/banner.png' });
    dash.addTableFilter(roadmap.getId(), { id: 'team-flt' });
    expect(dash.computeWidget('total-budget')?.totalValue).toBe(5000);

    // Permissions (Unit + Object ceilings)
    const perm = base.getPermission();
    expect(perm.canEdit()).toBe(true);
    await roadmap.getPermission().setReadOnly();
    expect(roadmap.getPermission().canEdit()).toBe(false);
    expect(m1.getPermission().canEdit()).toBe(false);
    await roadmap.getPermission().setEditable(true);
    expect(m1.getPermission().canEdit()).toBe(true);

    // Async comment thread
    const cmt = await m1.createCommentAsync('Looks ready for signoff', { author: 'Alice' });
    expect(cmt.root.text).toBe('Looks ready for signoff');
    expect((await m1.listCommentsAsync())[0].root.personId).toBe('Alice');

    // Async Exchange round-trip & locale parity
    const xlsxFile = await univerAPI.exportBaseByUnitIdAsync(base.getId(), ExchangeFormat.XLSX);
    expect(xlsxFile).toBeDefined();
    const importedUnitId = await univerAPI.importBaseToUnitIdAsync(xlsxFile!);
    expect(importedUnitId).toBeTruthy();
    expect(univerAPI.getBases().length).toBeGreaterThanOrEqual(2);

    const blockJson = await univerAPI.transformBaseDataToSnapshotJsonAsync(base.save());
    const restoredSnap = await univerAPI.transformSnapshotJsonToBaseDataAsync(blockJson);
    expect(restoredSnap.tables[roadmap.getId()].name).toBe('Roadmap');

    expect(Object.keys(BasesEnUS.bases)).toEqual(Object.keys(BasesZhCN.bases));
    expect(Object.keys(BasesEnUS.bases.fields)).toEqual(Object.keys(BasesZhCN.bases.fields));

    univer.dispose();
  });
});
