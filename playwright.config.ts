import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { defineConfig, devices } from '@playwright/test';

function resolveLocalChromiumLaunchOptions(): { channel?: string; executablePath?: string } {
  if (process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH) {
    return { executablePath: process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH };
  }
  // Prefer installed system Chrome when Playwright's exact revision binary has not been downloaded yet
  const macChrome = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
  const cacheDir = path.join(os.homedir(), 'Library', 'Caches', 'ms-playwright');
  const has1248 = fs.existsSync(
    path.join(cacheDir, 'chromium_headless_shell-1248', 'chrome-headless-shell-mac-arm64', 'chrome-headless-shell')
  );
  if (!has1248 && fs.existsSync(macChrome)) {
    return { channel: 'chrome' };
  }
  return {};
}

const playgroundPort = Number(process.env.PLAYGROUND_PORT || 5188);
const playgroundOrigin = process.env.PLAYWRIGHT_BASE_URL || `http://localhost:${playgroundPort}`;

export default defineConfig({
  testDir: './e2e',
  fullyParallel: false,
  forbidOnly: !!process.env.CI,
  retries: process.env.CI ? 1 : 0,
  workers: 1,
  timeout: 60_000,
  expect: {
    timeout: 15_000,
  },
  reporter: [['list']],
  use: {
    baseURL: playgroundOrigin,
    actionTimeout: 15_000,
    navigationTimeout: 30_000,
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
    viewport: { width: 1440, height: 900 },
  },
  projects: [
    {
      name: 'chromium',
      use: {
        ...devices['Desktop Chrome'],
        ...resolveLocalChromiumLaunchOptions(),
      },
    },
  ],
  webServer: {
    command: `pnpm --filter @yudaocode/univer-playground exec vite --port ${playgroundPort} --strictPort`,
    url: playgroundOrigin,
    reuseExistingServer: !process.env.PLAYGROUND_PORT,
    timeout: 60_000,
  },
});
