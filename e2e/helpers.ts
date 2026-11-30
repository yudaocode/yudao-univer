import { expect, type Frame, type Page } from '@playwright/test';

export function trackPageErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('pageerror', (err) => {
    const msg = err?.message || String(err);
    // Ignore benign ResizeObserver loop warnings in headless Chromium
    if (msg.includes('ResizeObserver loop')) return;
    errors.push(msg);
  });
  return errors;
}

export async function waitForEngineFrame(
  page: Page,
  expectedGlobal: 'pdf' | 'doc' | 'workbook'
): Promise<Frame> {
  const iframeLocator = page.locator('iframe').first();
  await expect(iframeLocator).toBeVisible({ timeout: 20_000 });

  const handle = await iframeLocator.elementHandle();
  const frame = await handle?.contentFrame();
  if (!frame) {
    throw new Error('Failed to resolve active engine iframe contentFrame');
  }

  await frame.waitForFunction(
    (key) => {
      const w = window as unknown as Record<string, unknown>;
      return Boolean(w.univer && w.univerAPI && w[key]);
    },
    expectedGlobal,
    { timeout: 25_000 }
  );

  return frame;
}
