import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-pdfs\/facade$/, replacement: resolve(__dirname, '../pdfs/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-pdfs\/jsx-runtime$/, replacement: resolve(__dirname, '../pdfs/src/jsx/jsx-runtime.ts') },
      { find: /^@yudaocode\/univer-pdfs\/jsx$/, replacement: resolve(__dirname, '../pdfs/src/jsx/index.ts') },
      { find: /^@yudaocode\/univer-pdfs$/, replacement: resolve(__dirname, '../pdfs/src/index.ts') },
      { find: /^@yudaocode\/univer-pdfs-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-pdfs-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-pdfs-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: {
    environment: 'node',
  },
});
