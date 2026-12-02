import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      '@yudaocode/univer-docs': resolve(__dirname, '../docs/src/index.ts'),
      '@yudaocode/univer-docs-ui': resolve(__dirname, './src/index.ts'),
    },
  },
  test: {
    environment: 'node',
  },
});
