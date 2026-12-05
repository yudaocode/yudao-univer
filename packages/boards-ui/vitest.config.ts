import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: { alias: { '@yudaocode/univer-boards': resolve(__dirname, '../boards/src/index.ts'), '@yudaocode/univer-boards-ui': resolve(__dirname, './src/index.ts') } },
  test: { environment: 'node' },
});
