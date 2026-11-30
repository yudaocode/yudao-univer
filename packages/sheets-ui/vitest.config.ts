import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      '@yudao/univer-sheets': resolve(__dirname, '../sheets/src/index.ts'),
      '@yudao/univer-sheets-ui': resolve(__dirname, './src/index.ts'),
    },
  },
  test: {
    environment: 'node',
  },
});
