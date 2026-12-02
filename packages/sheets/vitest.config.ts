import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      '@yudaocode/univer-sheets': resolve(__dirname, './src/index.ts'),
    },
  },
  test: {
    environment: 'node',
  },
});
