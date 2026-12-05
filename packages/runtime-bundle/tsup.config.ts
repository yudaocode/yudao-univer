import { defineConfig } from 'tsup';

const EXTERNALS = [
  /^@univerjs\//,
  /^@yudaocode\/univer-(pdfs|pdfs-ui|docs|docs-ui|sheets|sheets-ui)/,
  /^@yudao\/univer-(pdfs|pdfs-ui|docs|docs-ui|sheets|sheets-ui)/,
  'pdf-lib',
  'pdfjs-dist',
  'react',
  'react-dom',
  'react-dom/client',
  'rxjs',
];

const ENTRY = {
  index: 'src/index.ts',
  'excel-entry': 'src/excel-entry.ts',
  'word-entry': 'src/word-entry.ts',
  'pdf-entry': 'src/pdf-entry.ts',
  'vue-bridge': 'src/vue-bridge.ts',
  'browser-types': 'src/browser-types.ts',
};

export default defineConfig([
  {
    entry: ENTRY,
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
    entry: ENTRY,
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
    entry: ENTRY,
    format: ['esm', 'cjs'],
    outDir: 'lib/types',
    dts: { only: true },
    clean: true,
    external: EXTERNALS,
  },
]);
