import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pkgRoot = path.resolve(__dirname, '..');
const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
const esDir = path.join(pkgRoot, 'lib', 'es');
const distDir = path.join(pkgRoot, 'dist');

fs.mkdirSync(distDir, { recursive: true });

const esFiles = fs.existsSync(esDir)
  ? fs
      .readdirSync(esDir)
      .filter((f) => f.endsWith('.js'))
      .sort()
  : [];

const sharedChunks = esFiles.filter(
  (f) =>
    !['index.js', 'excel-entry.js', 'word-entry.js', 'pdf-entry.js', 'vue-bridge.js'].includes(f)
);

const manifest = {
  name: pkgJson.name,
  version: pkgJson.version,
  univerVersion: '1.6.2',
  generatedAt: new Date().toISOString(),
  entries: {
    index: './lib/es/index.js',
    excel: './lib/es/excel-entry.js',
    word: './lib/es/word-entry.js',
    pdf: './lib/es/pdf-entry.js',
    vue: './lib/es/vue-bridge.js',
  },
  sharedChunks: sharedChunks.map((c) => `./lib/es/${c}`),
  css: {
    common: ['@univerjs/design/lib/index.css', '@univerjs/ui/lib/index.css'],
    excel: [
      '@univerjs/docs-ui/lib/index.css',
      '@univerjs/drawing-ui/lib/index.css',
      '@univerjs/sheets-ui/lib/index.css',
      '@univerjs/sheets-drawing-ui/lib/index.css',
      '@univerjs/sheets-formula-ui/lib/index.css',
      '@univerjs/sheets-numfmt-ui/lib/index.css',
      '@univerjs/sheets-filter-ui/lib/index.css',
      '@univerjs/sheets-sort-ui/lib/index.css',
      '@univerjs/sheets-data-validation-ui/lib/index.css',
      '@univerjs/sheets-conditional-formatting-ui/lib/index.css',
      '@univerjs/sheets-hyper-link-ui/lib/index.css',
      '@univerjs/sheets-note-ui/lib/index.css',
      '@univerjs/sheets-crosshair-highlight/lib/index.css',
      '@univerjs/find-replace/lib/index.css',
      '@univerjs/sheets-table-ui/lib/index.css',
      '@univerjs/thread-comment-ui/lib/index.css',
      '@univerjs/sheets-thread-comment-ui/lib/index.css',
      '@yudaocode/univer-sheets-ui/lib/index.css',
    ],
    word: [
      '@univerjs/drawing-ui/lib/index.css',
      '@univerjs/docs-ui/lib/index.css',
      '@univerjs/docs-drawing-ui/lib/index.css',
      '@univerjs/docs-hyper-link-ui/lib/index.css',
      '@univerjs/find-replace/lib/index.css',
      '@univerjs/thread-comment-ui/lib/index.css',
      '@univerjs/docs-thread-comment-ui/lib/index.css',
      '@yudaocode/univer-docs-ui/lib/index.css',
    ],
    pdf: ['@yudaocode/univer-pdfs-ui/lib/index.css'],
  },
};

fs.writeFileSync(path.join(distDir, 'manifest.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');
