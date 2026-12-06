import fs from 'node:fs';
import http from 'node:http';
import type { Socket } from 'node:net';
import path from 'node:path';
import { expect, type Frame, type Page } from '@playwright/test';

export type EngineGlobalKey = 'pdf' | 'doc' | 'workbook' | 'base' | 'slideDeck' | 'board';

const ENGINE_URL_TOKEN: Record<EngineGlobalKey, string> = {
  pdf: 'engine=pdfs',
  doc: 'engine=docs',
  workbook: 'engine=sheets',
  base: 'engine=bases',
  slideDeck: 'engine=slides',
  board: 'engine=boards',
};

export const BROWSER_BUNDLE_DIR = path.resolve(__dirname, '../packages/runtime-bundle/browser');

export function mimeTypeForBrowserAsset(filePath: string): string {
  if (filePath.endsWith('.js') || filePath.endsWith('.mjs')) {
    return 'application/javascript; charset=utf-8';
  }
  if (filePath.endsWith('.css')) return 'text/css; charset=utf-8';
  if (filePath.endsWith('.json')) return 'application/json; charset=utf-8';
  if (filePath.endsWith('.ttf')) return 'font/ttf';
  if (filePath.endsWith('.woff2')) return 'font/woff2';
  if (filePath.endsWith('.bcmap')) return 'application/octet-stream';
  if (filePath.endsWith('.svg')) return 'image/svg+xml';
  if (filePath.endsWith('.png')) return 'image/png';
  if (filePath.endsWith('.wasm')) return 'application/wasm';
  return 'application/octet-stream';
}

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

export interface WaitForEngineFrameOptions {
  /** Optional substring or regex that the active iframe src/url must match (e.g. 'preset=pure'). */
  urlMatch?: string | RegExp;
  timeoutMs?: number;
}

/**
 * Deterministically resolves the active Playground engine iframe and waits until its Univer
 * instance and global handle (`pdf` | `doc` | `workbook` | `base` | `slideDeck` | `board`)
 * are fully initialized, retrying cleanly across React iframe remounts or navigations.
 */
export async function waitForEngineFrame(
  page: Page,
  expectedGlobal: EngineGlobalKey,
  options?: WaitForEngineFrameOptions
): Promise<Frame> {
  const timeoutMs = options?.timeoutMs ?? 30_000;
  const deadline = Date.now() + timeoutMs;
  const requiredToken = ENGINE_URL_TOKEN[expectedGlobal];
  const urlMatch = options?.urlMatch;

  const matchesUrl = (candidate: string): boolean => {
    if (!candidate || candidate === 'about:blank') return false;
    if (!candidate.includes(requiredToken)) return false;
    if (typeof urlMatch === 'string' && !candidate.includes(urlMatch)) return false;
    if (urlMatch instanceof RegExp && !urlMatch.test(candidate)) return false;
    return true;
  };

  const iframeLocator = page.locator('iframe').first();
  await expect(iframeLocator).toBeVisible({ timeout: Math.min(20_000, timeoutMs) });

  let lastErr: unknown = null;
  while (Date.now() < deadline) {
    try {
      const srcAttr = (await iframeLocator.getAttribute('src', { timeout: 2_000 })) ?? '';
      if (matchesUrl(srcAttr)) {
        const handle = await iframeLocator.elementHandle({ timeout: 2_000 });
        const frame = await handle?.contentFrame();
        await handle?.dispose();
        if (frame && !frame.isDetached() && matchesUrl(frame.url())) {
          const ready = await frame.evaluate((key) => {
            const w = window as unknown as Record<string, unknown>;
            return Boolean(w.univer && w.univerAPI && w[key]);
          }, expectedGlobal);
          if (ready && !frame.isDetached()) {
            return frame;
          }
        }
      }
    } catch (err) {
      // Transient frame detachment or navigation context reset while switching tabs; retry
      lastErr = err;
    }
    await page.waitForTimeout(50);
  }

  throw new Error(
    `Timed out after ${timeoutMs}ms waiting for engine frame "${expectedGlobal}" (${requiredToken})${
      lastErr ? `: ${String((lastErr as Error)?.message ?? lastErr)}` : ''
    }`
  );
}

export interface BrowserBundleServerHandle {
  origin: string;
  port: number;
  server: http.Server;
  close: () => Promise<void>;
}

export interface StartBrowserBundleServerOptions {
  hostHtml?: string;
  customHandler?: (req: http.IncomingMessage, res: http.ServerResponse, urlObj: URL) => boolean;
}

const DEFAULT_HOST_HTML = `<!doctype html>
<html>
<head><meta charset="utf-8" /></head>
<body style="margin:0;padding:0;">
  <div id="root" style="width:1024px;height:640px;"></div>
</body>
</html>`;

/**
 * Starts an ephemeral loopback HTTP server serving `/host.html` and `/browser/*` assets,
 * force-closing keep-alive sockets on teardown so Playwright tests never hang on `server.close()`.
 */
export async function startBrowserBundleServer(
  options?: StartBrowserBundleServerOptions
): Promise<BrowserBundleServerHandle> {
  const sockets = new Set<Socket>();
  const htmlBody = options?.hostHtml ?? DEFAULT_HOST_HTML;

  const server = http.createServer((req, res) => {
    const urlObj = new URL(req.url || '/', 'http://127.0.0.1');
    if (options?.customHandler?.(req, res, urlObj)) {
      return;
    }

    if (urlObj.pathname === '/host.html' || urlObj.pathname === '/') {
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-store',
      });
      res.end(htmlBody);
      return;
    }

    if (urlObj.pathname.startsWith('/browser/')) {
      const rel = decodeURIComponent(urlObj.pathname.slice('/browser/'.length));
      const full = path.resolve(BROWSER_BUNDLE_DIR, rel);
      if (
        !full.startsWith(BROWSER_BUNDLE_DIR) ||
        !fs.existsSync(full) ||
        fs.statSync(full).isDirectory()
      ) {
        res.writeHead(404, { 'Cache-Control': 'no-store' });
        res.end('Not found');
        return;
      }
      res.writeHead(200, {
        'Content-Type': mimeTypeForBrowserAsset(full),
        'Access-Control-Allow-Origin': '*',
        'Cache-Control': 'no-store',
      });
      res.end(fs.readFileSync(full));
      return;
    }

    res.writeHead(404, { 'Cache-Control': 'no-store' });
    res.end('Not found');
  });

  server.on('connection', (socket) => {
    sockets.add(socket);
    socket.on('close', () => sockets.delete(socket));
  });

  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
  const port = (server.address() as { port: number }).port;
  const origin = `http://127.0.0.1:${port}`;

  return {
    origin,
    port,
    server,
    close: async () => {
      (server as http.Server & { closeAllConnections?: () => void }).closeAllConnections?.();
      for (const s of sockets) {
        s.destroy();
      }
      sockets.clear();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    },
  };
}
