import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { Injector } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import { DocsUIFeatureService, IDocsUIFeatureService, resolveDocsUIFeatures } from '../index';

describe('@yudao/univer-docs-ui multi-instance isolation & bundle hygiene', () => {
  it('isolates modalOpen$, modalTab$, and features$ across multiple DI instances', () => {
    const injectorA = new Injector([[IDocsUIFeatureService, { useFactory: () => new DocsUIFeatureService({ sdtControls: true }) }]]);
    const injectorB = new Injector([[IDocsUIFeatureService, { useFactory: () => new DocsUIFeatureService({ sdtControls: false }) }]]);

    const srvA = injectorA.get(IDocsUIFeatureService);
    const srvB = injectorB.get(IDocsUIFeatureService);

    expect(srvA.getFeatures()).toEqual(resolveDocsUIFeatures({ sdtControls: true }));
    expect(srvB.getFeatures()).toEqual(resolveDocsUIFeatures({ sdtControls: false }));

    srvA.openModal('form');
    expect(srvA.isModalOpen()).toBe(true);
    expect(srvA.getModalTab()).toBe('form');
    // Instance B remains completely untouched!
    expect(srvB.isModalOpen()).toBe(false);
    expect(srvB.getModalTab()).toBe('preview');

    srvA.closeModal();
    expect(srvA.isModalOpen()).toBe(false);

    injectorA.dispose();
    injectorB.dispose();
  });

  it('keeps built lib/ bundles free of Node fs/zlib requires and duplicate facade DI identifiers', () => {
    const esBundle = resolve(__dirname, '../../lib/es/index.js');
    const docsFacadeCjs = resolve(__dirname, '../../../docs/lib/cjs/facade/index.js');
    if (existsSync(esBundle)) {
      const code = readFileSync(esBundle, 'utf8');
      expect(code).not.toContain('__require("fs")');
      expect(code).not.toContain('__require("zlib")');
    }
    if (existsSync(docsFacadeCjs)) {
      const facadeCode = readFileSync(docsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });
});
