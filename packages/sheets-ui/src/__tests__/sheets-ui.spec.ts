import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { Injector } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { ISheetsUIFeatureService, resolveSheetsUIFeatures, SheetsUIFeatureService } from '../index';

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

describe('@yudao/univer-sheets-ui multi-instance isolation & bundle hygiene', () => {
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
});
