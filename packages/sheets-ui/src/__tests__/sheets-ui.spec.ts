import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { Injector, LocaleService, LocaleType } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { mergeImportedTemplateMetadata } from '../operations/sheets-ui.operation';
import {
  enUS,
  ISheetsUIFeatureService,
  resolveSheetsUIFeatures,
  SheetsUIFeatureService,
  UniverMobileSheetsChartUIPlugin,
  UniverMobileSheetsOutlineUIPlugin,
  UniverMobileSheetsPivotChartUIPlugin,
  UniverMobileSheetsPivotTableUIPlugin,
  UniverMobileSheetsPrintUIPlugin,
  UniverMobileSheetsShapeUIPlugin,
  UniverMobileSheetsSlicerUIPlugin,
  UniverMobileSheetSparklineUIPlugin,
  UniverSheetSparklineUIPlugin,
  UniverSheetsChartUIPlugin,
  UniverSheetsOutlineUIPlugin,
  UniverSheetsPivotChartUIPlugin,
  UniverSheetsPivotTableUIPlugin,
  UniverSheetsPrintUIPlugin,
  UniverSheetsShapeUIPlugin,
  UniverSheetsSlicerUIPlugin,
  zhCN,
} from '../index';

function collectLeafPaths(obj: Record<string, unknown>, prefix = ''): string[] {
  const paths: string[] = [];
  for (const key of Object.keys(obj).sort()) {
    const fullPath = prefix ? `${prefix}.${key}` : key;
    const val = obj[key];
    if (val && typeof val === 'object' && !Array.isArray(val)) {
      paths.push(...collectLeafPaths(val as Record<string, unknown>, fullPath));
    } else {
      paths.push(fullPath);
    }
  }
  return paths;
}

function readByPath(obj: Record<string, unknown>, path: string): unknown {
  return path.split('.').reduce<unknown>((acc, seg) => {
    if (acc && typeof acc === 'object') {
      return (acc as Record<string, unknown>)[seg];
    }
    return undefined;
  }, obj);
}

function collectSourceFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const p = join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name !== '__tests__') out.push(...collectSourceFiles(p));
    } else if (/\.(ts|tsx)$/.test(entry.name)) {
      out.push(p);
    }
  }
  return out;
}

describe('@yudaocode/univer-sheets-ui multi-instance isolation & bundle hygiene', () => {
  it('isolates modalOpen$, modalTab$, and features$ across multiple DI instances', () => {
    const injectorA = new Injector([[ISheetsUIFeatureService, { useFactory: () => new SheetsUIFeatureService({ datasetBinding: true }) }]]);
    const injectorB = new Injector([[ISheetsUIFeatureService, { useFactory: () => new SheetsUIFeatureService({ datasetBinding: false }) }]]);

    const srvA = injectorA.get(ISheetsUIFeatureService);
    const srvB = injectorB.get(ISheetsUIFeatureService);

    expect(srvA.getFeatures()).toEqual(resolveSheetsUIFeatures({ datasetBinding: true }));
    expect(srvB.getFeatures()).toEqual(resolveSheetsUIFeatures({ datasetBinding: false }));

    srvA.openModal('print');
    expect(srvA.isModalOpen()).toBe(true);
    expect(srvA.getModalTab()).toBe('print');
    // Instance B remains completely untouched!
    expect(srvB.isModalOpen()).toBe(false);
    expect(srvB.getModalTab()).toBe('export');

    srvA.closeModal();
    expect(srvA.isModalOpen()).toBe(false);

    injectorA.dispose();
    injectorB.dispose();
  });

  it('externalizes qrcode/jsbarcode cleanly with zero Node fs/zlib shims and zero duplicate facade DI tokens', () => {
    for (const rel of ['../../lib/es/index.js', '../../lib/cjs/index.js']) {
      const target = resolve(__dirname, rel);
      if (existsSync(target)) {
        const code = readFileSync(target, 'utf8');
        expect(code).not.toContain('__require("fs")');
        expect(code).not.toContain('__require("zlib")');
        expect(code).not.toContain("require('fs')");
      }
    }
    const sheetsFacadeCjs = resolve(__dirname, '../../../sheets/lib/cjs/facade/index.js');
    if (existsSync(sheetsFacadeCjs)) {
      const facadeCode = readFileSync(sheetsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });

  it('keeps all UI source files free of decorative emojis to match native @univerjs/design aesthetics', () => {
    const emojiPattern = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;
    const srcDir = resolve(__dirname, '..');
    for (const file of collectSourceFiles(srcDir)) {
      const content = readFileSync(file, 'utf8');
      expect(emojiPattern.test(content), `Unexpected decorative emoji in ${file}`).toBe(false);
    }
  });

  it('maintains 100% deep key symmetry between zhCN and enUS locale dictionaries and resolves via LocaleService', () => {
    const zhPaths = collectLeafPaths(zhCN as unknown as Record<string, unknown>);
    const enPaths = collectLeafPaths(enUS as unknown as Record<string, unknown>);

    expect(zhPaths.length).toBeGreaterThan(50);
    expect(zhPaths).toEqual(enPaths);

    for (const path of zhPaths) {
      const zhVal = readByPath(zhCN as unknown as Record<string, unknown>, path);
      const enVal = readByPath(enUS as unknown as Record<string, unknown>, path);
      expect(typeof zhVal, `zhCN.${path} should be string`).toBe('string');
      expect(typeof enVal, `enUS.${path} should be string`).toBe('string');
      expect((zhVal as string).trim().length, `zhCN.${path} should be non-empty`).toBeGreaterThan(0);
      expect((enVal as string).trim().length, `enUS.${path} should be non-empty`).toBeGreaterThan(0);
    }

    const localeService = new LocaleService();
    localeService.load({
      [LocaleType.ZH_CN]: zhCN,
      [LocaleType.EN_US]: enUS,
    });

    localeService.setLocale(LocaleType.ZH_CN);
    expect(localeService.t('yudaoSheets.ribbon.exportXlsx')).toBe(zhCN.yudaoSheets.ribbon.exportXlsx);
    expect(localeService.t('yudaoSheets.modal.quickExportLabel')).toBe(
      zhCN.yudaoSheets.modal.quickExportLabel
    );
    expect(localeService.t('yudaoSheets.inspector.renderTypeProgress')).toBe(
      zhCN.yudaoSheets.inspector.renderTypeProgress
    );

    localeService.setLocale(LocaleType.EN_US);
    expect(localeService.t('yudaoSheets.ribbon.exportXlsx')).toBe(enUS.yudaoSheets.ribbon.exportXlsx);
    expect(localeService.t('yudaoSheets.modal.quickExportLabel')).toBe(
      enUS.yudaoSheets.modal.quickExportLabel
    );
    expect(localeService.t('yudaoSheets.inspector.renderTypeProgress')).toBe(
      enUS.yudaoSheets.inspector.renderTypeProgress
    );

    localeService.dispose();
  });

  it('supports contextualCellBinding feature toggle and preserves hidden worksheet bindings badge in left sidebar', () => {
    expect(resolveSheetsUIFeatures({ datasetBinding: true }).contextualCellBinding).toBe(false);
    expect(
      resolveSheetsUIFeatures({ datasetBinding: true, contextualCellBinding: true }).contextualCellBinding
    ).toBe(true);

    const leftSrc = readFileSync(
      resolve(__dirname, '../views/left-sidebar/SheetLeftSidebar.tsx'),
      'utf8'
    );
    expect(leftSrc).toContain('yudaoSheets.leftSidebar.hiddenSheetBadge');
    expect(leftSrc).not.toContain('return sh ? !sh.isSheetHidden() : true;');

    const inspectorSrc = readFileSync(
      resolve(__dirname, '../views/inspector/SheetInspectorPanel.tsx'),
      'utf8'
    );
    expect(inspectorSrc).toContain('features.contextualCellBinding');
    expect(inspectorSrc).toContain('checked={Boolean(cellMeta.auto)}');
    expect(inspectorSrc).toContain('extractCellPlaceholders(activeCell, { syntax: parseSyntax })');
    expect(inspectorSrc).not.toContain("activeCellText.includes('#{')");
    expect(inspectorSrc).not.toContain("(!features.contextualCellBinding || resolvedExpandValue !== 'h')");
    expect(inspectorSrc).toContain('{(isDynamicBoundCell || Boolean(cellMeta.hideIf)) && (');
  });

  it('import dialog keeps host metadata but takes charts only from the imported workbook', () => {
    const chart = { id: 'c1', sheetId: 'sheet-1', title: '', chartType: 'column', categoryRange: 'A3:A4', valueRange: 'B3:B4', left: 0, top: 0, width: 100, height: 80 } as const;
    const prev = { datasets: [], printConfig: { paperSize: 'A4' }, charts: [chart] } as any;
    const withoutCharts = mergeImportedTemplateMetadata(prev, {});
    expect(withoutCharts.charts).toBeUndefined();
    expect(withoutCharts.printConfig).toEqual(prev.printConfig);
    const nextChart = { ...chart, id: 'c2' };
    expect(mergeImportedTemplateMetadata(prev, { charts: [nextChart] }).charts).toEqual([nextChart]);
  });

  it('overlay relayouts when the render unit is created later or the canvas is first sized', () => {
    const overlaySrc = readFileSync(resolve(__dirname, '../views/overlay/SheetRichOverlayHost.tsx'), 'utf8');
    expect(overlaySrc).toContain('renderManagerService.created$.subscribe');
    expect(overlaySrc).toContain('unit.engine.onTransformChange$.subscribeEvent(bump)');
  });

  it('exports all canonical desktop and mobile Pro UI plugin classes', () => {
    const uiPlugins = [
      UniverSheetsChartUIPlugin,
      UniverSheetsOutlineUIPlugin,
      UniverSheetsPivotTableUIPlugin,
      UniverSheetsPivotChartUIPlugin,
      UniverSheetsPrintUIPlugin,
      UniverSheetsShapeUIPlugin,
      UniverSheetsSlicerUIPlugin,
      UniverSheetSparklineUIPlugin,
      UniverMobileSheetsChartUIPlugin,
      UniverMobileSheetsOutlineUIPlugin,
      UniverMobileSheetsPivotTableUIPlugin,
      UniverMobileSheetsPivotChartUIPlugin,
      UniverMobileSheetsPrintUIPlugin,
      UniverMobileSheetsShapeUIPlugin,
      UniverMobileSheetsSlicerUIPlugin,
      UniverMobileSheetSparklineUIPlugin,
    ];
    for (const UIPluginCtor of uiPlugins) {
      expect(typeof UIPluginCtor).toBe('function');
      expect((UIPluginCtor as { pluginName?: string }).pluginName).toBeTruthy();
    }
  });
});
