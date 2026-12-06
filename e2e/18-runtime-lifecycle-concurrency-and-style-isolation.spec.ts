import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('Runtime Lifecycle Stress: Out-of-Order saveToken Concurrency, Atomic Rollback, CSS Ref-Count & AbortSignal', () => {
  test('guarantees saveToken monotonicity under out-of-order async saves across Bases, Slides, and Boards workbenches', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0">
        <div id="b-host" style="width:800px;height:360px"></div>
        <div id="s-host" style="width:800px;height:360px"></div>
        <div id="w-host" style="width:800px;height:360px"></div>
      </body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);

        const [basesWb, slidesWb, boardsWb] = await Promise.all([
          loader.loadEntry('bases-workbench'),
          loader.loadEntry('slides-workbench'),
          loader.loadEntry('boards-workbench'),
        ]);

        const hBase = await basesWb.mountWorkbench(
          document.getElementById('b-host')!,
          basesWb.createEmptySnapshot({ name: 'InitBase' })
        );
        const hSlide = await slidesWb.mountWorkbench(
          document.getElementById('s-host')!,
          slidesWb.createEmptySnapshot({ name: 'InitSlides' })
        );
        const hBoard = await boardsWb.mountWorkbench(
          document.getElementById('w-host')!,
          boardsWb.createEmptySnapshot({ name: 'InitBoards' })
        );

        try {
          // Mutate Base -> T1 -> Mutate again -> T2 -> T2 finishes first -> late T1 arrives -> must reject T1 and stay clean!
          const bSnap1 = JSON.parse(JSON.stringify(hBase.getSnapshot()));
          bSnap1.name = 'Base-Rev-1';
          await hBase.loadSnapshot(bSnap1);
          const { saveToken: bT1 } = hBase.getSnapshotWithSaveToken();

          const bSnap2 = JSON.parse(JSON.stringify(hBase.getSnapshot()));
          bSnap2.name = 'Base-Rev-2';
          await hBase.loadSnapshot(bSnap2);
          const { saveToken: bT2 } = hBase.getSnapshotWithSaveToken();

          const bMarkT2 = hBase.markSaved(bT2);
          const bDirtyAfterT2 = hBase.isDirty();
          const bLateT1 = hBase.markSaved(bT1);
          const bDirtyAfterLateT1 = hBase.isDirty();

          // Cross-engine foreign token check: passing Base token to Slides handle MUST throw FOREIGN_SAVE_TOKEN
          let foreignSlideCode = '';
          try {
            hSlide.markSaved(bT2);
          } catch (err: any) {
            foreignSlideCode = err?.code || '';
          }

          // Mutate Board while save in flight -> markSaved(tA) keeps dirty=true
          const wSnap1 = JSON.parse(JSON.stringify(hBoard.getSnapshot()));
          wSnap1.name = 'Board-Rev-A';
          await hBoard.loadSnapshot(wSnap1);
          const { saveToken: wTA } = hBoard.getSnapshotWithSaveToken();

          const wSnap2 = JSON.parse(JSON.stringify(hBoard.getSnapshot()));
          wSnap2.name = 'Board-Rev-B';
          await hBoard.loadSnapshot(wSnap2);
          const wMarkWhileEditing = hBoard.markSaved(wTA);
          const wStillDirty = hBoard.isDirty();

          return {
            bMarkT2,
            bDirtyAfterT2,
            bLateT1,
            bDirtyAfterLateT1,
            foreignSlideCode,
            wMarkWhileEditing,
            wStillDirty,
          };
        } finally {
          await hBase.dispose();
          await hSlide.dispose();
          await hBoard.dispose();
        }
      }, srv.origin);

      expect(res.bMarkT2).toBe(true);
      expect(res.bDirtyAfterT2).toBe(false);
      expect(res.bLateT1).toBe(false);
      expect(res.bDirtyAfterLateT1).toBe(false);
      expect(res.foreignSlideCode).toBe('FOREIGN_SAVE_TOKEN');
      expect(res.wMarkWhileEditing).toBe(true);
      expect(res.wStillDirty).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('preserves existing live snapshot atomically when loadSnapshot rejects malformed payloads across all 6 engines', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0">
        <div id="c1" style="width:640px;height:320px"></div>
        <div id="c2" style="width:640px;height:320px"></div>
        <div id="c3" style="width:640px;height:320px"></div>
        <div id="c4" style="width:640px;height:320px"></div>
        <div id="c5" style="width:640px;height:320px"></div>
        <div id="c6" style="width:640px;height:320px"></div>
      </body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);

        const [sMod, dMod, pMod, bMod, slMod, bdMod] = await Promise.all([
          loader.loadEntry('sheets'),
          loader.loadEntry('docs'),
          loader.loadEntry('pdf-workbench'),
          loader.loadEntry('bases'),
          loader.loadEntry('slides'),
          loader.loadEntry('boards'),
        ]);

        const hSheet = await loader.mountDesigner(document.getElementById('c1')!, {
          type: 'excel',
          mode: 'edit',
          snapshot: sMod.createEmptySnapshot({ name: 'KeepSheet' }),
        });
        const hDoc = await loader.mountDesigner(document.getElementById('c2')!, {
          type: 'word',
          mode: 'edit',
          snapshot: dMod.createEmptyDocument({ title: 'KeepDoc' }),
        });
        const hPdf = await pMod.mountWorkbench(document.getElementById('c3')!, {
          snapshot: pMod.createEmptySnapshot({ name: 'KeepPdf' }),
        });
        const hBase = await loader.mountDesigner(document.getElementById('c4')!, {
          type: 'bases',
          mode: 'edit',
          snapshot: bMod.createEmptySnapshot({ name: 'KeepBase' }),
        });
        const hSlide = await loader.mountDesigner(document.getElementById('c5')!, {
          type: 'slides',
          mode: 'edit',
          snapshot: slMod.createEmptySnapshot({ name: 'KeepSlides' }),
        });
        const hBoard = await loader.mountDesigner(document.getElementById('c6')!, {
          type: 'boards',
          mode: 'edit',
          snapshot: bdMod.createEmptySnapshot({ name: 'KeepBoard' }),
        });

        const tryBadLoad = async (handle: any, bad: any) => {
          try {
            await handle.loadSnapshot(bad);
            return 'NO_ERROR';
          } catch (err: any) {
            return err?.code || err?.name || 'THROWN';
          }
        };

        try {
          const codes = await Promise.all([
            tryBadLoad(hSheet, { invalid: true }),
            tryBadLoad(hDoc, { body: { dataStream: 'no-crlf' } }),
            tryBadLoad(hPdf, null),
            tryBadLoad(hBase, { tables: {} }),
            tryBadLoad(hSlide, { slides: {} }),
            tryBadLoad(hBoard, 'corrupt'),
          ]);

          return {
            codes,
            keptNames: [
              hSheet.getSnapshot().name,
              hDoc.getSnapshot().title,
              hPdf.getSnapshot()?.name,
              hBase.getSnapshot().name,
              hSlide.getSnapshot().name,
              hBoard.getSnapshot().name,
            ],
          };
        } finally {
          await Promise.all([
            hSheet.dispose(),
            hDoc.dispose(),
            hPdf.dispose(),
            hBase.dispose(),
            hSlide.dispose(),
            hBoard.dispose(),
          ]);
        }
      }, srv.origin);

      for (const code of res.codes) {
        expect(['INVALID_SNAPSHOT', 'SNAPSHOT_INVALID']).toContain(code);
      }
      expect(res.keptNames).toEqual([
        'KeepSheet',
        'KeepDoc',
        'KeepPdf',
        'KeepBase',
        'KeepSlides',
        'KeepBoard',
      ]);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('reference-counts workbench stylesheets across concurrent instances and supports idempotent repeated dispose()', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0">
        <div id="inst-1" style="width:720px;height:360px"></div>
        <div id="inst-2" style="width:720px;height:360px"></div>
      </body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`, {
          styleReleasePolicy: 'workbench',
        });

        const h1 = await loader.mountDesigner(document.getElementById('inst-1')!, {
          type: 'boards',
          mode: 'workbench',
        });
        const refAfter1 = await loader.getStyleRefCount('boards-workbench');

        const h2 = await loader.mountDesigner(document.getElementById('inst-2')!, {
          type: 'boards',
          mode: 'workbench',
        });
        const refAfter2 = await loader.getStyleRefCount('boards-workbench');
        const hasStyleWithBoth = Boolean(
          document.querySelector('link[rel="stylesheet"][href*="boards-workbench.css"]')
        );

        // Dispose first instance + call dispose() a second time to verify idempotence!
        await h1.dispose();
        await h1.dispose();
        const refAfterDispose1 = await loader.getStyleRefCount('boards-workbench');
        const hasStyleAfterDispose1 = Boolean(
          document.querySelector('link[rel="stylesheet"][href*="boards-workbench.css"]')
        );

        // Dispose second instance -> refCount drops to 0 and workbench stylesheet detaches cleanly
        await h2.dispose();
        await h2.dispose();
        const refAfterDispose2 = await loader.getStyleRefCount('boards-workbench');
        const hasStyleAfterDispose2 = Boolean(
          document.querySelector('link[rel="stylesheet"][href*="boards-workbench.css"]')
        );

        return {
          refAfter1,
          refAfter2,
          hasStyleWithBoth,
          refAfterDispose1,
          hasStyleAfterDispose1,
          refAfterDispose2,
          hasStyleAfterDispose2,
        };
      }, srv.origin);

      expect(res).toEqual({
        refAfter1: 1,
        refAfter2: 2,
        hasStyleWithBoth: true,
        refAfterDispose1: 1,
        hasStyleAfterDispose1: true,
        refAfterDispose2: 0,
        hasStyleAfterDispose2: false,
      });
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('honors pre-aborted AbortSignal cleanly during mountDesigner without leaking DOM children or style ref-counts', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="abort-box" style="width:720px;height:360px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const box = document.getElementById('abort-box')!;

        const ac = new AbortController();
        ac.abort();
        let caughtName = '';
        try {
          await loader.mountDesigner(box, {
            type: 'slides',
            mode: 'workbench',
            signal: ac.signal,
          });
        } catch (err: any) {
          caughtName = err?.name || '';
        }

        const refCount = await loader.getStyleRefCount('slides-workbench');
        return {
          caughtName,
          childCount: box.children.length,
          refCount,
        };
      }, srv.origin);

      expect(res.caughtName).toBe('AbortError');
      expect(res.childCount).toBe(0);
      expect(res.refCount).toBe(0);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });
});
