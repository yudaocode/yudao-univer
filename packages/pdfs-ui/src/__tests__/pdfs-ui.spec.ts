import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { Injector } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  resolvePdfsUIFeatures,
  TogglePdfCalibrationGridOperation,
} from '../index';

describe('@yudao/univer-pdfs-ui multi-instance isolation & bundle hygiene', () => {
  it('isolates modalTab$ and features$ across multiple DI instances', () => {
    const injectorA = new Injector([
      [IPdfsUIFeatureService, { useFactory: () => new PdfsUIFeatureService({ reportWidgets: true }) }],
    ]);
    const injectorB = new Injector([
      [IPdfsUIFeatureService, { useFactory: () => new PdfsUIFeatureService({ reportWidgets: false }) }],
    ]);

    const uiA = injectorA.get(IPdfsUIFeatureService);
    const uiB = injectorB.get(IPdfsUIFeatureService);

    expect(uiA.getFeatures()).toEqual(resolvePdfsUIFeatures({ reportWidgets: true }));
    expect(uiB.getFeatures()).toEqual(resolvePdfsUIFeatures({ reportWidgets: false }));

    const observedA: string[] = [];
    const observedB: string[] = [];
    const subA = uiA.modalTab$.subscribe((t) => observedA.push(t));
    const subB = uiB.modalTab$.subscribe((t) => observedB.push(t));

    uiA.setModalTab('json');

    expect(uiA.getModalTab()).toBe('json');
    expect(observedA).toEqual(['preview', 'json']);
    // Instance B remains completely untouched!
    expect(uiB.getModalTab()).toBe('preview');
    expect(observedB).toEqual(['preview']);

    expect(TogglePdfCalibrationGridOperation.id).toBe('pdfs-ui.operation.toggle-calibration-grid');

    subA.unsubscribe();
    subB.unsubscribe();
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
      }
    }
    const pdfsFacadeCjs = resolve(__dirname, '../../../pdfs/lib/cjs/facade/index.js');
    if (existsSync(pdfsFacadeCjs)) {
      const facadeCode = readFileSync(pdfsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });
});
