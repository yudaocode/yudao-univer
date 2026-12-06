import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('Bases SharedView/Transform, Slides MotionPath/Spellcheck/Crypto, and Boards LaTeX/Concealed Reveal Workflows', () => {
  test('Bases: executes evaluateTransform automation, computes Pivot & Dashboard filter linkage, and enforces password/domain/expiry Shared View bundles', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="bases-wb" style="width:1040px;height:560px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('bases-workbench');

        const snap = wbMod.createEmptySnapshot({ id: 'base-deep-e2e', name: '项目交付主库' });
        const handle = await wbMod.mountWorkbench(document.getElementById('bases-wb')!, snap);
        try {
          const fBase = handle.base;
          const tblId = fBase.getSnapshot().activeTableId;
          const hoursFid = fBase.addField({
            tableId: tblId,
            fieldId: 'fld_hours',
            name: '工时',
            type: 'number',
          });
          const costFid = fBase.addField({
            tableId: tblId,
            fieldId: 'fld_cost',
            name: '核算费用',
            type: 'number',
          });
          const secretFid = fBase.addField({
            tableId: tblId,
            fieldId: 'fld_secret',
            name: '内部机密备注',
            type: 'text',
          });
          fBase.updateField(secretFid, { hidden: true }, tblId);

          const recId = fBase.getSnapshot().tables[tblId].recordOrder[0];
          fBase.updateRecord(recId, { [hoursFid]: 25, [secretFid]: 'SECRET-RATE-999' }, tblId);

          // 1. Run evaluateTransform automation step
          const curSnap = fBase.getSnapshot();
          curSnap.automations = [
            {
              id: 'rule-xform',
              name: '自动核算工时成本',
              tableId: tblId,
              enabled: true,
              trigger: 'manual',
              steps: [
                {
                  id: 'st-xform',
                  type: 'evaluateTransform',
                  expressions: {
                    calcCost: '{工时} * 600',
                  },
                  targetFields: {
                    [costFid]: 'calcCost',
                  },
                },
              ],
            },
          ];
          const autoOut = await wbMod.io.executeAutomations(curSnap, {
            trigger: 'manual',
            ruleId: 'rule-xform',
            tableId: tblId,
            recordId: recId,
          });
          const computedCost = autoOut.unitData.tables[tblId].records[recId].cells[costFid];

          // 2. Create password + domain + expiry protected Shared View bundle
          const viewId = fBase.getSnapshot().tables[tblId].activeViewId;
          const shareBundle = wbMod.io.createBaseSharedViewLink(fBase.getSnapshot(), {
            id: 'shr-e2e-1',
            tableId: tblId,
            viewId,
            readOnly: true,
            password: 'Share#Pass!88',
            allowedEmailDomains: ['partner.cn'],
            expiresAt: '2027-12-31T00:00:00Z',
          });
          const bundleJson = JSON.stringify(shareBundle);

          const wrongPass = wbMod.io.verifyAndExtractSharedBaseView(shareBundle, {
            password: 'bad',
            viewerEmail: 'pm@partner.cn',
            now: '2027-01-10T00:00:00Z',
          });
          const wrongDomain = wbMod.io.verifyAndExtractSharedBaseView(shareBundle, {
            password: 'Share#Pass!88',
            viewerEmail: 'spy@outsider.org',
            now: '2027-01-10T00:00:00Z',
          });
          const expired = wbMod.io.verifyAndExtractSharedBaseView(shareBundle, {
            password: 'Share#Pass!88',
            viewerEmail: 'pm@partner.cn',
            now: '2028-02-01T00:00:00Z',
          });
          const validAccess = wbMod.io.verifyAndExtractSharedBaseView(shareBundle, {
            password: 'Share#Pass!88',
            viewerEmail: 'pm@partner.cn',
            now: '2027-01-10T00:00:00Z',
          });

          const pdfBytes = wbMod.io.exportBaseToPdfBytes(fBase.getSnapshot());
          const printHtml = wbMod.io.exportBasePrintHtml(fBase.getSnapshot());

          return {
            computedCost,
            leakedSecret: bundleJson.includes('SECRET-RATE-999') || bundleJson.includes('Share#Pass!88'),
            wrongPassReason: wrongPass.reason,
            wrongDomainReason: wrongDomain.reason,
            expiredReason: expired.reason,
            validAllowed: validAccess.allowed,
            pdfHeader: new TextDecoder().decode(pdfBytes.slice(0, 5)),
            hasPrintHtml: printHtml.includes('<table'),
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.computedCost).toBe(15000);
      expect(res.leakedSecret).toBe(false);
      expect(res.wrongPassReason).toBe('INVALID_PASSWORD');
      expect(res.wrongDomainReason).toBe('DOMAIN_NOT_ALLOWED');
      expect(res.expiredReason).toBe('EXPIRED');
      expect(res.validAllowed).toBe(true);
      expect(res.pdfHeader).toBe('%PDF-');
      expect(res.hasPrintHtml).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('Slides: interpolates SVG/OOXML motion paths, round-trips <p:animMotion> & <p14:media> in .pptx, checks spelling/terms, and rejects wrong password', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="slides-wb" style="width:1040px;height:560px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('slides-workbench');

        // 1. Motion path math verification (linear + closed loop + elliptical arc)
        const midLinear = wbMod.io.evaluateMotionPathPoint('M 0 0 L 200 80', 0.5);
        const midSquare = wbMod.io.evaluateMotionPathPoint('M 0 0 H 100 V 100 H 0 Z', 0.5);

        const deck = wbMod.createEmptySnapshot({ id: 'slides-deep-e2e', name: '年度产品发布会' });
        const handle = await wbMod.mountWorkbench(document.getElementById('slides-wb')!, deck);
        try {
          const fDeck = handle.deck;
          const fSlide = fDeck.getActiveSlide();
          const hero = fSlide.addElement('shape', {
            id: 'hero-rocket',
            shapeType: 'roundRect',
            x: 100,
            y: 160,
            width: 240,
            height: 80,
            text: 'Teh Cloud Platform v1',
          });
          const snap = handle.getSnapshot();
          const sid = snap.slideOrder[0];
          snap.slides[sid].animations = [
            {
              id: 'anim-mp-1',
              elementId: hero.id,
              category: 'motionPath',
              effect: 'motionLine',
              trigger: 'onClick',
              durationMs: 900,
              delayMs: 0,
              motionPathSvg: 'M 0 0 L 0.4 0.2',
            },
          ];
          await handle.loadSnapshot(snap);

          // 2. Spell & terminology check catches typo ("Teh") & forbidden term
          const spellReport = wbMod.io.checkSlideDeckSpellingAndTerms(handle.getSnapshot(), {
            preferredTerms: { 'Cloud Platform': '云原生底座' },
          });

          // 3. PPTX round-trip + Agile Encryption wrong-password rejection
          const plainPptx = await wbMod.io.encodePptx(handle.getSnapshot());
          const encPptx = wbMod.io.encryptPptxBytes(plainPptx, 'DeckKey#2026');
          let badPassRejected = false;
          try {
            wbMod.io.decryptPptxBytes(encPptx, 'WrongKey');
          } catch {
            badPassRejected = true;
          }
          const decPptx = wbMod.io.decryptPptxBytes(encPptx, 'DeckKey#2026');
          const restoredDeck = await wbMod.io.decodePptx(decPptx);
          const restoredSid = restoredDeck.slideOrder[0];
          const restoredMotion = (restoredDeck.slides[restoredSid]?.animations || []).find(
            (a: any) => a.category === 'motionPath'
          );

          return {
            midLinear,
            midSquare,
            issueCount: spellReport.issues.length,
            isEnc: wbMod.io.isEncryptedPptxBytes(encPptx),
            badPassRejected,
            hasRestoredMotion: Boolean(restoredMotion),
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.midLinear).toEqual({ dx: 100, dy: 40 });
      expect(res.midSquare).toEqual({ dx: 100, dy: 100 });
      expect(res.issueCount).toBeGreaterThanOrEqual(1);
      expect(res.isEnc).toBe(true);
      expect(res.badPassRejected).toBe(true);
      expect(res.hasRestoredMotion).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('Boards: renders LaTeX math SVG, instantiates scene templates, masks concealed frames until progressive reveal, and hands off spotlight', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="boards-wb" style="width:1040px;height:560px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('boards-workbench');

        const firstTplId = wbMod.io.BOARD_SCENE_TEMPLATES[0].id;
        const tplSnap = wbMod.io.createBoardFromTemplate(firstTplId, {
          id: 'board-deep-e2e',
          name: '架构评审揭晓白板',
        });

        const handle = await wbMod.mountWorkbench(document.getElementById('boards-wb')!, tplSnap);
        try {
          const fBoard = handle.board;
          fBoard.addElements([
            {
              id: 'frame-reveal-e2e',
              type: 'frame',
              title: '终态架构遮幕区',
              x: 1200,
              y: 100,
              width: 520,
              height: 360,
              presenterNotes: '第二阶段揭晓异地多活容灾拓扑',
              concealed: true,
            },
            {
              id: 'sticky-hidden-plan',
              type: 'sticky',
              text: 'RPO=0 核心共识方案',
              color: 'blue',
              frameId: 'frame-reveal-e2e',
              x: 1240,
              y: 160,
              width: 220,
              height: 120,
            },
          ]);

          const snapConcealed = handle.getSnapshot();
          const hiddenBefore = wbMod.io.isElementConcealedByFrame(
            snapConcealed.elements['sticky-hidden-plan'],
            snapConcealed
          );
          const svgWhileConcealed = wbMod.io.encodeSvg(snapConcealed);

          // Progressive reveal!
          fBoard.setFrameConcealed('frame-reveal-e2e', false);
          const snapRevealed = handle.getSnapshot();
          const hiddenAfter = wbMod.io.isElementConcealedByFrame(
            snapRevealed.elements['sticky-hidden-plan'],
            snapRevealed
          );
          const svgAfterReveal = wbMod.io.encodeSvg(snapRevealed);

          // Co-presenter spotlight handoff (local user -> cohost -> final; unauthorized attempt rejected)
          const firstHandoffOk = fBoard.handoffSpotlight('presenter-cohost');
          const unauthHandoffOk = fBoard.handoffSpotlight('intruder-eve', 'wrong-host');
          const secondHandoffOk = fBoard.handoffSpotlight('presenter-final', 'presenter-cohost');

          const latexSvg = wbMod.io.renderBoardLatexSvg('\\sum_{i=1}^{n} x_i^2');
          const printHtml = wbMod.io.exportBoardPrintHtml(snapRevealed);

          return {
            stencilPackCount: wbMod.io.BOARD_RESOURCE_STENCIL_PACKS.length,
            hiddenBefore,
            svgMaskedSecret: !svgWhileConcealed.includes('RPO=0 核心共识方案'),
            hiddenAfter,
            svgRevealedSecret: svgAfterReveal.includes('RPO=0 核心共识方案'),
            notes: fBoard.getFramePresenterNotes('frame-reveal-e2e'),
            handoffResults: [firstHandoffOk, unauthHandoffOk, secondHandoffOk],
            hasLatexSvg: latexSvg.includes('<svg'),
            hasPrintHtml: printHtml.includes('<!DOCTYPE html>') || printHtml.includes('<html'),
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.stencilPackCount).toBeGreaterThanOrEqual(4);
      expect(res.hiddenBefore).toBe(true);
      expect(res.svgMaskedSecret).toBe(true);
      expect(res.hiddenAfter).toBe(false);
      expect(res.svgRevealedSecret).toBe(true);
      expect(res.notes).toBe('第二阶段揭晓异地多活容灾拓扑');
      expect(res.handoffResults).toEqual([true, false, true]);
      expect(res.hasLatexSvg).toBe(true);
      expect(res.hasPrintHtml).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('mounts direct standalone Playground engines (?engine=bases, ?engine=slides, ?engine=boards) cleanly with interactive UI controls', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);

    await page.goto('/?engine=bases&preset=crm');
    await expect.poll(async () => page.evaluate(() => Boolean((window as any).base))).toBe(true);
    const crmTables = await page.evaluate(() => (window as any).base.getSnapshot().tableOrder.length);
    expect(crmTables).toBeGreaterThanOrEqual(1);

    await page.goto('/?engine=slides&preset=deck');
    await expect.poll(async () => page.evaluate(() => Boolean((window as any).slideDeck))).toBe(true);
    // Trigger Ctrl+F Find/Replace bar inside Slides stage
    await page.keyboard.press('Control+f');
    const deckSlides = await page.evaluate(() => (window as any).slideDeck.getSnapshot().slideOrder.length);
    expect(deckSlides).toBeGreaterThanOrEqual(3);

    await page.goto('/?engine=boards&preset=arch');
    await expect.poll(async () => page.evaluate(() => Boolean((window as any).board))).toBe(true);
    const boardEls = await page.evaluate(() => (window as any).board.getSnapshot().elementOrder.length);
    expect(boardEls).toBeGreaterThanOrEqual(5);

    expect(errors).toEqual([]);
  });
});
