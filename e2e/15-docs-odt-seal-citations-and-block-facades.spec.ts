import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('Docs ODT Bidirectional Round-Trip, SHA-512 Cryptographic Seal, Live Formulas & Fine-Grained Block Facades', () => {
  test('round-trips CJK contracts through OpenDocument .odt and detects 1-character tampering via SHA-512 document signature', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="doc-odt-view" style="width:920px;height:520px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const docsMod = await loader.loadEntry('docs');

        const text = '第一条 融资授信总额度为人民币伍佰万元整（¥5,000,000.00）。\r第二条 逾期违约金按日万分之三计收。';
        const snap = docsMod.createEmptyDocument({
          id: 'doc-odt-seal-e2e',
          title: '授信主协议',
          body: {
            dataStream: `${text}\r\n`,
            paragraphs: [{ startIndex: 36 }, { startIndex: text.length }],
            sectionBreaks: [{ startIndex: text.length + 1 }],
            textRuns: [{ st: 0, ed: 12, ts: { bl: 1, fs: 14 } }],
            customBlocks: [],
            tables: [],
            customRanges: [],
          },
        });

        // 1. ODT round-trip
        const odtBytes = docsMod.io.encodeOdt(snap);
        const restoredOdt = docsMod.io.decodeOdt(odtBytes, 'doc-from-odt');
        const viewHandle = await loader.mountDesigner(document.getElementById('doc-odt-view')!, {
          type: 'word',
          mode: 'view',
          snapshot: restoredOdt,
        });
        const mountedStream = viewHandle.getSnapshot().body?.dataStream ?? '';
        await viewHandle.dispose();

        // 2. SHA-512 canonical signature & tamper detection
        const unsignedVerify = docsMod.io.verifyDocSnapshotSignature(snap);
        const signedSnap = docsMod.io.signDocSnapshotWithDigest(snap, {
          signerName: '首席合规官·陈墨',
          reason: '法务终审定稿',
          location: '上海',
          signedAt: '2026-12-06T10:00:00.000Z',
        });
        const intactVerify = docsMod.io.verifyDocSnapshotSignature(signedSnap);

        const tamperedSnap = JSON.parse(JSON.stringify(signedSnap));
        tamperedSnap.body.dataStream = tamperedSnap.body.dataStream.replace('5,000,000.00', '9,000,000.00');
        const tamperedVerify = docsMod.io.verifyDocSnapshotSignature(tamperedSnap);

        return {
          odtPk: [odtBytes[0], odtBytes[1]],
          mountedHasAmount: mountedStream.includes('5,000,000.00'),
          mountedHasClause2: mountedStream.includes('万分之三'),
          unsignedValid: unsignedVerify.valid,
          intactValid: intactVerify.valid,
          intactSigner: intactVerify.signerName,
          digestLen: intactVerify.digestHex?.length ?? 0,
          tamperedValid: tamperedVerify.valid,
          tamperedReason: tamperedVerify.failureReason,
        };
      }, srv.origin);

      expect(res.odtPk).toEqual([0x50, 0x4b]);
      expect(res.mountedHasAmount).toBe(true);
      expect(res.mountedHasClause2).toBe(true);
      expect(res.unsignedValid).toBe(false);
      expect(res.intactValid).toBe(true);
      expect(res.intactSigner).toBe('首席合规官·陈墨');
      expect(res.digestLen).toBe(128);
      expect(res.tamperedValid).toBe(false);
      expect(res.tamperedReason).toBe('CONTENT_OR_METADATA_TAMPERED');
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('evaluates cross-unit FDocumentFormula, citations, and block-level facades inside live docs-workbench', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="doc-wb-blocks" style="width:1024px;height:560px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('docs-workbench');

        const snap = wbMod.createEmptyDocument({
          id: 'doc-blocks-16301',
          title: '技术架构白皮书',
          body: {
            dataStream: '核心性能与安全评估报告。\r\n',
            paragraphs: [{ startIndex: 12 }],
            sectionBreaks: [{ startIndex: 13 }],
            textRuns: [],
            customBlocks: [],
            tables: [],
            customRanges: [],
          },
        });

        const handle = await wbMod.mountWorkbench(document.getElementById('doc-wb-blocks')!, {
          snapshot: snap,
        });
        try {
          const fDoc = handle.univerAPI.getActiveEnterpriseDoc();
          const callout = fDoc.insertCallout({
            preset: 'info',
            title: '架构原则',
            text: '前后端双通道零静默降级',
          });
          const quote = fDoc.insertQuote({
            text: '可靠性优先于隐式兜底。',
            citation: '系统工程规范',
          });
          const codeBlock = fDoc.insertCodeBlock({
            language: 'typescript',
            code: 'export const STRICT = true;',
          });
          const latex = fDoc.insertLatexFormula({
            latex: 'E = mc^2',
            displayMode: true,
          });
          fDoc.startMacroRecording('格式审计宏');
          const recordedMacro = fDoc.stopMacroRecording('格式审计宏');

          const formulaVal = wbMod.io.evaluateDocLiveFormula(
            handle.getSnapshot(),
            "=ROUND(AVERAGE('[SLA]Metrics'!A1:A3), 2)",
            {
              externalUnits: {
                SLA: {
                  Metrics: { A1: 99.95, A2: 99.99, A3: 99.94 },
                },
              },
            }
          );

          const docxBytes = await wbMod.io.encodeDocx(handle.getSnapshot());
          const reDecoded = await wbMod.io.decodeDocx(docxBytes);
          const restoredMeta = wbMod.io.readTemplateMetadata(reDecoded.snapshot);

          return {
            hasCallout: Boolean(callout),
            hasQuote: Boolean(quote),
            hasCode: Boolean(codeBlock),
            hasLatex: Boolean(latex),
            macroName: recordedMacro.name,
            formulaVal: String(formulaVal?.evaluatedString ?? formulaVal?.rawValue ?? ''),
            restoredCallouts: (restoredMeta.callouts || []).length,
            restoredCodes: (restoredMeta.codeBlocks || []).length,
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.hasCallout).toBe(true);
      expect(res.hasQuote).toBe(true);
      expect(res.hasCode).toBe(true);
      expect(res.hasLatex).toBe(true);
      expect(res.macroName).toBe('格式审计宏');
      expect(res.formulaVal).toContain('99.96');
      expect(res.restoredCallouts).toBeGreaterThanOrEqual(1);
      expect(res.restoredCodes).toBeGreaterThanOrEqual(1);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('rejects wrong password on MS-OFFCRYPTO Agile Encrypted .docx and preserves exact bytes on valid decryption', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const docsMod = await loader.loadEntry('docs');

        const snap = docsMod.createEmptyDocument({
          id: 'doc-crypto-neg',
          body: {
            dataStream: '绝密并购对价条款：¥88,000,000。\r\n',
            paragraphs: [{ startIndex: 21 }],
            sectionBreaks: [{ startIndex: 22 }],
            textRuns: [],
            customBlocks: [],
            tables: [],
            customRanges: [],
          },
        });

        const plainDocx = await docsMod.io.encodeDocx(snap);
        const encrypted = docsMod.io.encryptDocxBytes(plainDocx, 'VaultKey!2026');
        let wrongRejected = false;
        try {
          docsMod.io.decryptDocxBytes(encrypted, 'WrongKey!0000');
        } catch {
          wrongRejected = true;
        }
        const decrypted = docsMod.io.decryptDocxBytes(encrypted, 'VaultKey!2026');
        const sameLength = decrypted.byteLength === plainDocx.byteLength;
        const decoded = await docsMod.io.decodeDocx(decrypted);

        return {
          isEnc: docsMod.io.isEncryptedDocxBytes(encrypted),
          isPlainEnc: docsMod.io.isEncryptedDocxBytes(plainDocx),
          wrongRejected,
          sameLength,
          restoredText: decoded.snapshot.body?.dataStream ?? '',
        };
      }, srv.origin);

      expect(res.isEnc).toBe(true);
      expect(res.isPlainEnc).toBe(false);
      expect(res.wrongRejected).toBe(true);
      expect(res.sameLength).toBe(true);
      expect(res.restoredText).toContain('88,000,000');
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('exports filled Markdown, standalone HTML, and vector PDF from structured Word templates with dataset bindings', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const docsMod = await loader.loadEntry('docs');

        const raw = '甲方：${contract.partyA}，签约金额：${contract.amount}元。\r\n';
        const snap = docsMod.createEmptyDocument({
          id: 'doc-fill-3fmt',
          body: {
            dataStream: raw,
            paragraphs: [{ startIndex: raw.length - 2 }],
            sectionBreaks: [{ startIndex: raw.length - 1 }],
            textRuns: [],
            customBlocks: [],
            tables: [],
            customRanges: [],
          },
        });
        const data = { contract: { partyA: '芋道云计算有限公司', amount: '360000' } };
        const md = docsMod.io.encodeMarkdown(snap, data);
        const html = docsMod.io.encodeHtml(snap, data);
        const filled = docsMod.io.fillTemplate(snap, data);
        const pdf = docsMod.io.encodePdf(filled);

        return {
          mdOk: md.includes('芋道云计算有限公司') && md.includes('360000'),
          htmlOk: html.includes('芋道云计算有限公司'),
          pdfHdr: new TextDecoder().decode(pdf.slice(0, 5)),
          pdfLen: pdf.byteLength,
        };
      }, srv.origin);

      expect(res.mdOk).toBe(true);
      expect(res.htmlOk).toBe(true);
      expect(res.pdfHdr).toBe('%PDF-');
      expect(res.pdfLen).toBeGreaterThan(300);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });
});
