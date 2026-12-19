import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: [
      {
        find: /^@yudaocode\/univer-sheets$/,
        replacement: resolve(__dirname, './src/index.ts'),
      },
      {
        find: /^@univerjs\/drawing$/,
        replacement: resolve(
          __dirname,
          '../runtime-bundle/node_modules/@univerjs/drawing/lib/es/index.js'
        ),
      },
      {
        find: /^@univerjs\/sheets-drawing\/facade$/,
        replacement: resolve(
          __dirname,
          '../runtime-bundle/node_modules/@univerjs/sheets-drawing/lib/es/facade.js'
        ),
      },
      {
        find: /^@univerjs\/sheets-drawing$/,
        replacement: resolve(
          __dirname,
          '../runtime-bundle/node_modules/@univerjs/sheets-drawing/lib/es/index.js'
        ),
      },
      {
        find: /^@univerjs\/thread-comment\/facade$/,
        replacement: resolve(
          __dirname,
          '../runtime-bundle/node_modules/@univerjs/thread-comment/lib/es/facade.js'
        ),
      },
      {
        find: /^@univerjs\/thread-comment$/,
        replacement: resolve(
          __dirname,
          '../runtime-bundle/node_modules/@univerjs/thread-comment/lib/es/index.js'
        ),
      },
    ],
  },
  test: {
    environment: 'node',
  },
});
