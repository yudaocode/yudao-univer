import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-slides\/facade$/, replacement: resolve(__dirname, '../slides/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-slides\/locale\/(.*)$/, replacement: resolve(__dirname, '../slides/src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-slides$/, replacement: resolve(__dirname, '../slides/src/index.ts') },
      { find: /^@yudaocode\/univer-slides-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-slides-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-slides-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: { environment: 'node' },
});
