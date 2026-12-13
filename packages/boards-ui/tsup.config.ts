import { copyFileSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { defineConfig } from 'tsup';

const BASE_EXTERNALS = [
  '@univerjs/core',
  '@univerjs/core/facade',
  '@univerjs/design',
  '@univerjs/engine-render',
  '@univerjs/ui',
  '@yudaocode/univer-boards',
  '@yudaocode/univer-boards/facade',
  'react',
  'react-dom',
  'react/jsx-runtime',
  'rxjs',
  'pdf-lib',
];
const FACADE_EXTERNALS = [...BASE_EXTERNALS, '@yudaocode/univer-boards-ui'];
const MAIN_ENTRIES = {
  index: 'src/index.ts',
  'locale/zh-CN': 'src/locale/zh-CN.ts',
  'locale/en-US': 'src/locale/en-US.ts',
};
const FACADE_ENTRIES = {
  'facade/index': 'src/facade/index.ts',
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
    onSuccess: async () => {
      mkdirSync(resolve(__dirname, 'lib'), { recursive: true });
      copyFileSync(resolve(__dirname, 'src/styles/index.css'), resolve(__dirname, 'lib/index.css'));
    },
  },
  {
    entry: FACADE_ENTRIES,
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
    entry: FACADE_ENTRIES,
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
    entry: FACADE_ENTRIES,
    outDir: 'lib/types',
    dts: { only: true },
    clean: false,
    external: FACADE_EXTERNALS,
  },
]);
