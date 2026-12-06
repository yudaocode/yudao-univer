import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-bases\/facade$/, replacement: resolve(__dirname, '../bases/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-bases\/locale\/(.*)$/, replacement: resolve(__dirname, '../bases/src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-bases$/, replacement: resolve(__dirname, '../bases/src/index.ts') },
      { find: /^@yudaocode\/univer-bases-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-bases-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-bases-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: { environment: 'node' },
});
