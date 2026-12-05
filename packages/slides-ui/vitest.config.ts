import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: { alias: { '@yudaocode/univer-slides': resolve(__dirname, '../slides/src/index.ts'), '@yudaocode/univer-slides-ui': resolve(__dirname, './src/index.ts') } },
  test: { environment: 'node' },
});
