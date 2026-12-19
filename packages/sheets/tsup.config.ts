import { defineConfig } from 'tsup';

const BASE_EXTERNALS = [
  '@univerjs/core',
  '@univerjs/core/facade',
  '@univerjs/engine-formula',
  '@univerjs/engine-formula/facade',
  '@univerjs/sheets',
  '@univerjs/sheets/facade',
  '@univerjs/sheets-drawing',
  '@univerjs/sheets-drawing/facade',
  '@univerjs/thread-comment',
  'rxjs',
];
const FACADE_EXTERNALS = [...BASE_EXTERNALS, '@yudaocode/univer-sheets'];

export default defineConfig([
  {
    entry: { index: 'src/index.ts' },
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
    entry: { index: 'src/index.ts' },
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
    entry: { index: 'src/index.ts' },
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
