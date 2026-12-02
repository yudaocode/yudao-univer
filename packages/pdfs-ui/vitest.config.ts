import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      '@yudaocode/univer-pdfs': resolve(__dirname, '../pdfs/src/index.ts'),
      '@yudaocode/univer-pdfs-ui': resolve(__dirname, './src/index.ts'),
    },
  },
  test: {
    environment: 'node',
  },
});
