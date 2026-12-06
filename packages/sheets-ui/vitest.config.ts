import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-sheets\/facade$/, replacement: resolve(__dirname, '../sheets/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-sheets$/, replacement: resolve(__dirname, '../sheets/src/index.ts') },
      { find: /^@yudaocode\/univer-sheets-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-sheets-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-sheets-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: {
    environment: 'node',
  },
});
