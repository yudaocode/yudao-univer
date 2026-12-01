import { defineConfig } from 'tsup';

const EXTERNALS = [
  /^@univerjs\//,
  /^@yudao\/univer-(pdfs|pdfs-ui|docs|docs-ui|sheets|sheets-ui)/,
  'react',
  'react-dom',
  'react-dom/client',
  'rxjs',
];

export default defineConfig([
  {
    entry: {
      index: 'src/index.ts',
      'excel-entry': 'src/excel-entry.ts',
      'word-entry': 'src/word-entry.ts',
      'pdf-entry': 'src/pdf-entry.ts',
      'vue-bridge': 'src/vue-bridge.ts',
    },
    format: ['esm'],
    splitting: true,
    outDir: 'lib/es',
    dts: false,
    sourcemap: true,
    clean: true,
    external: EXTERNALS,
    outExtension: () => ({ js: '.js' }),
  },
  {
    entry: {
      index: 'src/index.ts',
      'excel-entry': 'src/excel-entry.ts',
      'word-entry': 'src/word-entry.ts',
      'pdf-entry': 'src/pdf-entry.ts',
      'vue-bridge': 'src/vue-bridge.ts',
    },
    format: ['cjs'],
    splitting: false,
    outDir: 'lib/cjs',
    dts: false,
    sourcemap: true,
    clean: true,
    external: EXTERNALS,
    outExtension: () => ({ js: '.cjs' }),
  },
  {
    entry: {
      index: 'src/index.ts',
      'excel-entry': 'src/excel-entry.ts',
      'word-entry': 'src/word-entry.ts',
      'pdf-entry': 'src/pdf-entry.ts',
      'vue-bridge': 'src/vue-bridge.ts',
    },
    format: ['esm', 'cjs'],
    outDir: 'lib/types',
    dts: { only: true },
    clean: true,
    external: EXTERNALS,
  },
]);
