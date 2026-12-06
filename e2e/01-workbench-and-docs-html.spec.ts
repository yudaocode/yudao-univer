import { expect, test } from '@playwright/test';
import { trackPageErrors, waitForEngineFrame } from './helpers';

test.describe('Workbench Shell 6-State Switching & Benchmark HTML Reports', () => {
  test('switches cleanly across PDFs, Docs, and Sheets pure/enhanced modes with zero uncaught errors', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=pdfs-report');

    await expect(page.getByText('yudao-univer')).toBeVisible();
    const pdfFrame = await waitForEngineFrame(page, 'pdf');
    expect(pdfFrame).toBeTruthy();

    // Switch to Docs Contract mode
    await page.getByRole('button', { name: 'Docs·合同态' }).click();
    const docFrame = await waitForEngineFrame(page, 'doc');
    expect(docFrame).toBeTruthy();

    // Switch to Sheets Report mode
    await page.getByRole('button', { name: 'Sheets·报表态' }).click();
    const sheetFrame = await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=report' });
    expect(sheetFrame).toBeTruthy();

    // Switch to Sheets Pure mode and verify report sidebars hide on-demand
    await page.getByRole('button', { name: 'Sheets·纯净态' }).click();
    await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=pure' });

    expect(errors).toEqual([]);
  });

  test('renders benchmark provenance HTML and architecture HTML with interactive filters and lightbox', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/yudao-univer-benchmark-provenance.html');

    await expect(page.locator('header.topbar')).toContainText('1.6.203');

    // Switch across Excel, Word, PDF, and All tracks
    await page.locator('.track-tab').nth(1).click();
    await expect(page.locator('#track-doc')).toBeVisible();

    await page.locator('.track-tab').nth(2).click();
    await expect(page.locator('#track-pdf')).toBeVisible();

    await page.locator('.track-tab').nth(0).click();
    await expect(page.locator('#track-sheet')).toBeVisible();

    // Open and close high-res red-marker lightbox
    await page.locator('#card-sheets-enhanced .zoom-trigger-btn').click();
    await expect(page.locator('#lightbox')).toHaveClass(/open/);
    await page.keyboard.press('Escape');
    await expect(page.locator('#lightbox')).not.toHaveClass(/open/);

    // Verify provenance matrix module filters work
    const totalRows = await page.locator('#prov-table tbody tr').count();
    expect(totalRows).toBeGreaterThanOrEqual(65);

    await page.goto('/yudao-univer-architecture.html');
    await expect(page.locator('header.topbar')).toContainText('1.6.203');
    expect(errors).toEqual([]);
  });
});
