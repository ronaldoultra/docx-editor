// Browser test for the report worker of the example app (`template-report-generation`
// task 5.1): `fillTemplate` and `exportPdf` run in a dedicated Web Worker with no DOM, and the
// worker returns the PDF bytes of the "Sales by date" report.
import { expect, test } from '@playwright/test';

test('fills the sales report and exports it as PDF in a dedicated Web Worker', async ({ page }) => {
  const workers: string[] = [];
  page.on('worker', (worker) => workers.push(worker.url()));
  const fontRequests: string[] = [];
  page.on('request', (request) => {
    if (/\.(ttf|otf)$/.test(new URL(request.url()).pathname)) fontRequests.push(request.url());
  });

  await page.goto('/');
  await page.getByTestId('report-worker-run').click();
  const result = page.getByTestId('report-worker-result');
  await expect(result).toBeVisible({ timeout: 60_000 });

  // The worker returned PDF bytes.
  await expect(result).toHaveAttribute('data-ok', 'true');
  await expect(result).toHaveAttribute('data-header', '%PDF-');
  expect(Number(await result.getAttribute('data-pages'))).toBeGreaterThan(0);
  expect(Number(await result.getAttribute('data-bytes'))).toBeGreaterThan(1000);
  const href = await result.getByRole('link', { name: 'Baixar' }).getAttribute('href');
  const tail = await page.evaluate(async (url) => {
    const bytes = new Uint8Array(await (await fetch(url!)).arrayBuffer());
    return new TextDecoder().decode(bytes.subarray(bytes.length - 6)).trim();
  }, href);
  expect(tail).toBe('%%EOF');

  // The work ran in a dedicated worker, which has no DOM.
  expect(workers).toHaveLength(1);
  await expect(result).toHaveAttribute('data-has-document', 'false');
  await expect(result).toHaveAttribute('data-has-window', 'false');

  // The worker loaded the packaged font faces, so no standard PDF font stands in.
  expect(fontRequests.length).toBeGreaterThan(0);
  expect(await result.getAttribute('data-pdf-warnings')).not.toContain('standard-font-fallback');

  // The page kept painting frames while the worker ran. A fill and export on the page itself
  // would block it for the whole run.
  expect(Number(await result.getAttribute('data-frame-gap'))).toBeLessThan(500);
});
