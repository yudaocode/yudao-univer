import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: { alias: { '@yudaocode/univer-bases': resolve(__dirname, '../bases/src/index.ts'), '@yudaocode/univer-bases-ui': resolve(__dirname, './src/index.ts') } },
  test: { environment: 'node' },
});
