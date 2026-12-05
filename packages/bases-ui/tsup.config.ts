import { copyFileSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { defineConfig } from 'tsup';

const EXTERNALS = ["@univerjs/core","@univerjs/design","@univerjs/engine-render","@univerjs/ui","@yudaocode/univer-bases","react","react-dom","react/jsx-runtime","rxjs","jsbarcode","qrcode"];
const ENTRIES = { index: 'src/index.ts', 'locale/zh-CN': 'src/locale/zh-CN.ts', 'locale/en-US': 'src/locale/en-US.ts' };

export default defineConfig([
  { entry: ENTRIES, format: ['esm'], outDir: 'lib/es', dts: false, sourcemap: true, clean: true, external: EXTERNALS, outExtension: () => ({ js: '.js' }), onSuccess: async () => { mkdirSync(resolve(__dirname, 'lib'), { recursive: true }); copyFileSync(resolve(__dirname, 'src/styles/index.css'), resolve(__dirname, 'lib/index.css')); } },
  { entry: ENTRIES, format: ['cjs'], outDir: 'lib/cjs', dts: false, sourcemap: true, clean: true, external: EXTERNALS, outExtension: () => ({ js: '.js' }) },
  { entry: ENTRIES, outDir: 'lib/types', dts: { only: true }, clean: true, external: EXTERNALS },
]);
