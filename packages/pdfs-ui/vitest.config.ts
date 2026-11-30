import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      '@yudao/univer-pdfs': resolve(__dirname, '../pdfs/src/index.ts'),
      '@yudao/univer-pdfs-ui': resolve(__dirname, './src/index.ts'),
    },
  },
  test: {
    environment: 'node',
  },
});
