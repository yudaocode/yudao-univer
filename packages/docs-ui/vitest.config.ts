import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      { find: /^@yudaocode\/univer-docs\/facade$/, replacement: resolve(__dirname, '../docs/src/facade/index.ts') },
      { find: /^@yudaocode\/univer-docs$/, replacement: resolve(__dirname, '../docs/src/index.ts') },
      { find: /^@yudaocode\/univer-docs-ui\/facade$/, replacement: resolve(__dirname, './src/facade/index.ts') },
      { find: /^@yudaocode\/univer-docs-ui\/locale\/(.*)$/, replacement: resolve(__dirname, './src/locale/$1.ts') },
      { find: /^@yudaocode\/univer-docs-ui$/, replacement: resolve(__dirname, './src/index.ts') },
    ],
  },
  test: {
    environment: 'node',
  },
});
