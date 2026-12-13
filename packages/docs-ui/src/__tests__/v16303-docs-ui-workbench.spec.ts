import {
  ICommandService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { RediContext, RibbonInsertGroup } from '@univerjs/ui';
import {
  buildStructuredDocData,
  DeleteDocColumnGroupCommand,
  DOC_CITATION_STYLES,
  getColumnGroupConfigFromSnapshot,
  InsertDocColumnGroupCommand,
  InsertDocTableOfAuthoritiesCommand,
  listDocAuthorityCitations,
  MarkDocAuthorityCitationCommand,
  RemoveDocAuthorityCitationCommand,
  SetDocCitationStyleCommand,
  SetDocColumnsCommand,
  UniverDocsExtPlugin,
  UpdateDocColumnGroupCommand,
  UpdateDocTableOfAuthoritiesCommand,
} from '@yudaocode/univer-docs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { yudaoDocsMenuSchema } from '../controllers/menu.schema';
import enUS from '../locale/en-US';
import zhCN from '../locale/zh-CN';
import { DocsUIFeatureService, IDocsUIFeatureService } from '../services/docs-ui-feature.service';
import { DocInspectorPanel } from '../views/inspector/DocInspectorPanel';

function collectLeafKeys(obj: Record<string, unknown>, prefix = ''): string[] {
  const keys: string[] = [];
  for (const [k, v] of Object.entries(obj)) {
    const path = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      keys.push(...collectLeafKeys(v as Record<string, unknown>, path));
    } else {
      keys.push(path);
    }
  }
  return keys.sort();
}

describe('v1.6.303 Docs-UI Workbench Enhancements', () => {
  it('keeps zh-CN and en-US locales 100% symmetric and registers Table of Authorities ribbon action', () => {
    expect(collectLeafKeys(zhCN)).toEqual(collectLeafKeys(enUS));
    const insertOthersGroup = (yudaoDocsMenuSchema as Record<string, Record<string, any>>)[
      RibbonInsertGroup.OTHERS
    ];
    expect(insertOthersGroup).toBeDefined();
    const toaMenuEntry = insertOthersGroup['yudao-docs-ui.menu.insert-toa'];
    expect(toaMenuEntry).toBeDefined();
    const builtItem = toaMenuEntry.menuItemFactory({} as any);
    expect(builtItem.id).toBe('yudao-docs-ui.menu.insert-toa');
    expect(builtItem.commandId).toBe(InsertDocTableOfAuthoritiesCommand.id);
    expect(builtItem.title).toBe('yudaoDocs.ribbon.insertToa');
  });

  it('exposes all 12 citation styles, Table of Authorities controls, and Multi-Column configuration card in DocInspectorPanel', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      bookmarks: true,
      paragraphAdvancedLayout: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const unitId = 'v16303-ui-workbench-doc';
    const docSnap = buildStructuredDocData({
      id: unitId,
      title: '法规引证与多栏分栏工作台验证',
      blocks: [
        { kind: 'paragraph', segments: ['第一条 当事人应当按照约定全面履行自己的义务。'] },
        { kind: 'paragraph', segments: ['第二条 违约责任与争议管辖适用相关法律规定。'] },
      ],
    });
    const docModel = univer.createUnit(UniverInstanceType.UNIVER_DOC, docSnap);
    const cmd = injector.get(ICommandService);

    // 1. Verify switching among all 12 citation styles
    expect(DOC_CITATION_STYLES).toHaveLength(12);
    for (const style of DOC_CITATION_STYLES) {
      expect(
        cmd.syncExecuteCommand(SetDocCitationStyleCommand.id, {
          unitId,
          style,
        })
      ).toBe(true);
    }

    // 2. Mark authority citations & insert/update Table of Authorities via commands wired to UI
    expect(
      cmd.syncExecuteCommand(MarkDocAuthorityCitationCommand.id, {
        unitId,
        options: {
          shortCitation: '民法典第509条',
          longCitation: '《中华人民共和国民法典》第五百零九条',
          category: 'statutes',
          offset: 5,
        },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(MarkDocAuthorityCitationCommand.id, {
        unitId,
        options: {
          shortCitation: '指导案例67号',
          longCitation: '最高人民法院指导案例67号',
          category: 'cases',
          passim: true,
          offset: 20,
        },
      })
    ).toBe(true);
    expect(listDocAuthorityCitations(docModel.getSnapshot())).toHaveLength(2);

    expect(
      cmd.syncExecuteCommand(InsertDocTableOfAuthoritiesCommand.id, {
        unitId,
        options: { category: 'all', includePassim: true, leader: 'dot', offset: 0 },
      })
    ).toBe(true);
    expect(cmd.syncExecuteCommand(UpdateDocTableOfAuthoritiesCommand.id, { unitId })).toBe(true);

    // 3. Configure Multi-Column layout (3 columns -> unequal left-narrow -> update gap/separator)
    expect(
      cmd.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
        unitId,
        columnCount: 3,
        options: { gapPt: 18, equalWidth: true, separatorLine: true },
      })
    ).toBe(true);
    expect(getColumnGroupConfigFromSnapshot(docModel.getSnapshot())?.columnCount).toBe(3);

    expect(
      cmd.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
        unitId,
        columnCount: 2,
        options: { gapPt: 24, widthRatios: [0.35, 0.65], equalWidth: false, separatorLine: true },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
        unitId,
        patch: { gapPt: 28.35, separatorLine: true },
      })
    ).toBe(true);
    expect(getColumnGroupConfigFromSnapshot(docModel.getSnapshot())?.widthRatios).toEqual([0.35, 0.65]);

    // 4. Render DocInspectorPanel and verify all 12 citation options, TOA card, and Multi-Column card
    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );

    expect(inspectorHtml).toContain('data-testid="yudao-citation-style-select"');
    for (const style of DOC_CITATION_STYLES) {
      expect(inspectorHtml).toContain(`value="${style}"`);
    }
    expect(inspectorHtml).toContain('Bluebook');
    expect(inspectorHtml).toContain('OSCOLA');
    expect(inspectorHtml).toContain('Chicago');
    expect(inspectorHtml).toContain('Vancouver');
    expect(inspectorHtml).toContain('Turabian');

    expect(inspectorHtml).toContain('data-testid="yudao-table-of-authorities-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-toa-short-input"');
    expect(inspectorHtml).toContain('data-testid="yudao-toa-long-input"');
    expect(inspectorHtml).toContain('data-testid="yudao-toa-category-select"');
    expect(inspectorHtml).toContain('data-testid="yudao-mark-authority-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-insert-toa-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-update-toa-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-toa-entry-item"');
    expect(inspectorHtml).toContain('《中华人民共和国民法典》第五百零九条');
    expect(inspectorHtml).toContain('最高人民法院指导案例67号');

    expect(inspectorHtml).toContain('data-testid="yudao-multi-column-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-1"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-2"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-3"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-4"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-left-narrow"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-preset-right-narrow"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-gap-input"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-gap-unit-select"');
    expect(inspectorHtml).toContain('data-testid="yudao-column-separator-checkbox"');
    expect(inspectorHtml).toContain('data-testid="yudao-remove-column-group-btn"');

    // 5. Remove authority citation & clear multi-column group (1 column / DeleteDocColumnGroupCommand)
    const firstAuthorityId = listDocAuthorityCitations(docModel.getSnapshot())[0]!.id;
    expect(
      cmd.syncExecuteCommand(RemoveDocAuthorityCitationCommand.id, {
        unitId,
        id: firstAuthorityId,
      })
    ).toBe(true);
    expect(listDocAuthorityCitations(docModel.getSnapshot())).toHaveLength(1);

    expect(
      cmd.syncExecuteCommand(SetDocColumnsCommand.id, {
        unitId,
        columnCount: 1,
      })
    ).toBe(true);
    expect(getColumnGroupConfigFromSnapshot(docModel.getSnapshot())).toBeUndefined();

    expect(
      cmd.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
        unitId,
        columnCount: 4,
      })
    ).toBe(true);
    expect(cmd.syncExecuteCommand(DeleteDocColumnGroupCommand.id, { unitId })).toBe(true);
    expect(getColumnGroupConfigFromSnapshot(docModel.getSnapshot())).toBeUndefined();

    univer.dispose();
  });
});
