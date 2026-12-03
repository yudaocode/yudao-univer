import { expect, test } from '@playwright/test';
import { trackPageErrors } from './helpers';

test.describe('Dual-Host Unified IO & Word Template Protocol Acceptance E2E', () => {
  test('demonstrates browser/server targets, server error manual switch retry, import cancel vs confirm without auto-save, and Word template reopen + fill preview + direct DOCX export across Vue3 and Vben hosts', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=host-acceptance');

    await expect(page.getByTestId('switch-host-vue3')).toBeVisible();
    await expect(page.getByTestId('host-save-count')).toContainText('落库次数: 0');

    // 1. Generate real sample XLSX bytes from built-in browser codec
    const xlsxByteArray: number[] = await page.evaluate(async () =>
      (window as any).__hostAcceptance.buildSampleImportXlsxBytes()
    );
    const xlsxBuffer = Buffer.from(xlsxByteArray);

    // 2. Host A (Vue3, defaultIoTarget='server') + simulated server 503 failure -> manual switch to browser & retry
    await page.getByTestId('host-simulate-server-error').check();
    await page.getByTestId('host-open-import-modal').click();

    const modal = page.getByTestId('yudao-io-modal');
    await expect(modal).toBeVisible();
    await expect(page.getByTestId('yudao-io-target-browser')).toContainText('浏览器处理');
    await expect(page.getByTestId('yudao-io-target-server')).toContainText('服务端处理');

    await page.getByTestId('yudao-io-file-input').setInputFiles({
      name: 'candidate-report.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: xlsxBuffer,
    });

    // Server 503 error surfaces explicitly without silent fallback
    await expect(page.getByTestId('yudao-io-error-banner')).toContainText('503');
    // Click manual switch-and-retry -> switches to browser codec without re-picking file!
    await page.getByTestId('yudao-io-switch-retry').click();

    await expect(page.getByTestId('yudao-io-staged-result')).toBeVisible();
    await expect(page.getByTestId('yudao-io-staged-result')).toContainText('candidate-report.xlsx');

    // 3. Click CANCEL -> active designer snapshot MUST remain untouched!
    await page.getByTestId('yudao-io-cancel-import').click();
    await expect(page.getByTestId('yudao-io-staged-result')).toHaveCount(0);

    const sheetNamesAfterCancel: string[] = await page.evaluate(() => {
      const snap = (window as any).__hostAcceptance.getActiveSnapshot();
      return Object.values(snap.sheets || {}).map((s: any) => s.name);
    });
    expect(sheetNamesAfterCancel).toEqual(['订单报表']);

    // 4. Uncheck server error, import via server adapter (returns compatibility warning), and click CONFIRM
    await page.getByTestId('host-simulate-server-error').uncheck();
    await page.getByTestId('yudao-io-target-server').click();
    await page.getByTestId('yudao-io-file-input').setInputFiles({
      name: 'server-verified.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: xlsxBuffer,
    });

    await expect(page.getByTestId('yudao-io-staged-result')).toBeVisible();
    await expect(page.getByTestId('yudao-io-warnings')).toContainText('服务端 POI 解析提示');

    await page.getByTestId('yudao-io-confirm-import').click();

    // Active workbook now has the 2 imported sheets, while host saveCount is STILL 0!
    const sheetNamesAfterConfirm: string[] = await page.evaluate(() => {
      const snap = (window as any).__hostAcceptance.getActiveSnapshot();
      return Object.values(snap.sheets || {}).map((s: any) => s.name);
    });
    expect(sheetNamesAfterConfirm).toEqual(['导入汇总表', '导入附表']);
    await expect(page.getByTestId('host-save-count')).toContainText('落库次数: 0');

    // Host explicitly persists snapshot
    await page.getByTestId('host-save-btn').click();
    await expect(page.getByTestId('host-save-count')).toContainText('落库次数: 1');

    // 5. Same Word Template authored/saved in Host A (Vue3) & reopened in Host B (Vben5)
    await page.getByTestId('switch-doc-word').click();
    await expect(page.getByTestId('yudao-table-row-loops-card')).toBeVisible();

    // Update row loop emptyStrategy to 'placeholder' on Host A and save
    await page.evaluate(() => {
      (window as any).__hostAcceptance.setWordRowLoopInActiveDesigner('items', 'placeholder');
    });
    await page.getByTestId('host-save-btn').click();
    await expect(page.getByTestId('host-save-count')).toContainText('落库次数: 2');

    // Switch to Host B (Vben5) -> reopens exact same Word template snapshot!
    await page.getByTestId('switch-host-vben').click();
    await expect(page.getByTestId('yudao-table-row-loops-card')).toBeVisible();

    const reopenedWordMeta = await page.evaluate(() => {
      const snap = (window as any).__hostAcceptance.getActiveSnapshot();
      const res = (snap.resources || []).find((r: any) => r.name === 'YUDAO_DOCS_TEMPLATE_RESOURCE');
      return res ? JSON.parse(res.data) : null;
    });
    expect(reopenedWordMeta?.tableRowLoops?.['tbl-items:1']).toMatchObject({
      tableId: 'tbl-items',
      rowIndex: 1,
      listKey: 'items',
      repeatHeaderRow: true,
      emptyStrategy: 'placeholder',
      emptyPlaceholderText: '暂无签约明细',
    });

    // 6. Backend fill simulation (0 rows & 3 rows) -> Read-only Viewer + Direct Browser DOCX Export
    await page.getByTestId('word-fill-preview-0').click();
    await expect(page.getByTestId('word-readonly-viewer-panel')).toBeVisible();
    await expect(page.getByTestId('word-exported-docx-summary')).toContainText('暂无签约明细');

    await page.getByTestId('word-fill-preview-3').click();
    await expect(page.getByTestId('word-exported-docx-summary')).toContainText('表行数=4');
    await expect(page.getByTestId('word-exported-docx-summary')).toContainText('工业交换机');

    await page.getByTestId('word-export-filled-docx').click();
    await expect(page.getByTestId('word-exported-docx-summary')).toContainText('浏览器直出 DOCX 成功');
    await expect(page.getByTestId('word-exported-docx-summary')).toContainText('解码复核表行数=4');

    expect(errors).toEqual([]);
  });
});
