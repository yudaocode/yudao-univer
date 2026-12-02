import { describe, expect, it } from 'vitest';
import { createVueDesignerController, loadUniverRuntime } from '../index';

describe('@yudaocode/univer-runtime-bundle', () => {
  it(
    'lazily resolves excel, word, and pdf entry modules with pure codec helpers',
    async () => {
      const [excelMod, wordMod, pdfMod] = await Promise.all([
        loadUniverRuntime('excel'),
        loadUniverRuntime('word'),
        loadUniverRuntime('pdf'),
      ]);

      expect(typeof excelMod.mountWorkbook).toBe('function');
      expect(typeof excelMod.encodeXlsx).toBe('function');
      expect(typeof excelMod.decodeXlsx).toBe('function');

      expect(typeof wordMod.mountDoc).toBe('function');
      expect(typeof wordMod.encodeDocx).toBe('function');
      expect(typeof wordMod.decodeDocx).toBe('function');

      expect(typeof pdfMod.mountPdf).toBe('function');
      expect(typeof pdfMod.encodePdf).toBe('function');
      expect(typeof pdfMod.toPdfmeTemplate).toBe('function');
    },
    30_000
  );

  it('creates a clean Vue3 / Vben5 lifecycle controller without requiring Vue runtime', () => {
    const ctrl = createVueDesignerController({
      onSave: async () => {},
    });
    expect(ctrl.getHandle()).toBeNull();
    expect(() => ctrl.unmount()).not.toThrow();
  });
});
