import { copyFileSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { defineConfig } from 'tsup';

const EXTERNALS = [
  '@univerjs/core',
  '@univerjs/design',
  '@univerjs/engine-render',
  '@univerjs/icons',
  '@univerjs/ui',
  '@yudaocode/univer-pdfs',
  'react',
  'react-dom',
  'react/jsx-runtime',
  'rxjs',
  'pdfjs-dist',
  'qrcode',
  'jsbarcode',
];

export default defineConfig([
  {
    entry: {
      index: 'src/index.ts',
      worker: 'src/worker.ts',
      'locale/zh-CN': 'src/locale/zh-CN.ts',
      'locale/en-US': 'src/locale/en-US.ts',
    },
    format: ['esm'],
    outDir: 'lib/es',
    dts: false,
    sourcemap: true,
    clean: true,
    external: EXTERNALS,
    outExtension: () => ({ js: '.js' }),
    onSuccess: async () => {
      mkdirSync(resolve(__dirname, 'lib'), { recursive: true });
      copyFileSync(resolve(__dirname, 'src/styles/index.css'), resolve(__dirname, 'lib/index.css'));
    },
  },
  {
    entry: {
      index: 'src/index.ts',
      worker: 'src/worker.ts',
      'locale/zh-CN': 'src/locale/zh-CN.ts',
      'locale/en-US': 'src/locale/en-US.ts',
    },
    format: ['cjs'],
    outDir: 'lib/cjs',
    dts: false,
    sourcemap: true,
    clean: true,
    external: EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: {
      index: 'src/index.ts',
      worker: 'src/worker.ts',
      'locale/zh-CN': 'src/locale/zh-CN.ts',
      'locale/en-US': 'src/locale/en-US.ts',
    },
    outDir: 'lib/types',
    dts: { only: true },
    clean: true,
    external: EXTERNALS,
  },
]);
