import { defineConfig } from 'tsup';

const BASE_EXTERNALS = ['@univerjs/core', '@univerjs/core/facade', 'rxjs', 'pdf-lib'];
const FACADE_EXTERNALS = [...BASE_EXTERNALS, '@yudaocode/univer-slides'];
const MAIN_ENTRIES = {
  index: 'src/index.ts',
  'locale/zh-CN': 'src/locale/zh-CN.ts',
  'locale/en-US': 'src/locale/en-US.ts',
};

export default defineConfig([
  {
    entry: MAIN_ENTRIES,
    format: ['esm'],
    outDir: 'lib/es',
    dts: false,
    sourcemap: true,
    clean: true,
    external: BASE_EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: { 'facade/index': 'src/facade/index.ts' },
    format: ['esm'],
    outDir: 'lib/es',
    dts: false,
    sourcemap: true,
    clean: false,
    external: FACADE_EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: MAIN_ENTRIES,
    format: ['cjs'],
    outDir: 'lib/cjs',
    dts: false,
    sourcemap: true,
    clean: true,
    external: BASE_EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: { 'facade/index': 'src/facade/index.ts' },
    format: ['cjs'],
    outDir: 'lib/cjs',
    dts: false,
    sourcemap: true,
    clean: false,
    external: FACADE_EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: MAIN_ENTRIES,
    outDir: 'lib/types',
    dts: { only: true },
    clean: true,
    external: BASE_EXTERNALS,
  },
  {
    entry: { 'facade/index': 'src/facade/index.ts' },
    outDir: 'lib/types',
    dts: { only: true },
    clean: false,
    external: FACADE_EXTERNALS,
  },
]);
