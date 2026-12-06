import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-boards\/facade$/, replacement: resolve(__dirname, '../boards/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-boards$/, replacement: resolve(__dirname, '../boards/src/index.ts') },
      { find: /^@yudaocode\/univer-boards-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-boards-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-boards-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: { environment: 'node' },
});
