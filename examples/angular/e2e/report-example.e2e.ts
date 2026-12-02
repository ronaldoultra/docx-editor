// Browser tests for the "Sales by date" report example (`template-report-generation` task 7.3):
// the mock API data fills the template in a Web Worker, new data fills it again, and the open
// report downloads as DOCX and as PDF.
import { expect, test, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';

const status = (page: Page) => page.getByTestId('report-status');
const pages = (page: Page) => page.locator('.docx-page');

/** Wait until the example received `count` `reportFilled` outputs. */
async function filled(page: Page, count: number) {
  await expect(status(page)).toHaveAttribute('data-fills', String(count), { timeout: 30_000 });
  await expect(status(page)).toHaveText('Relatório preenchido.');
}

/** The last page, scrolled into view: the editor paints only the pages near the view. */
async function lastPage(page: Page) {
  const last = pages(page).last();
  await last.scrollIntoViewIfNeeded();
  await expect(last).toHaveAttribute('data-materialized', 'true');
  return last;
}

async function downloaded(page: Page, button: string): Promise<Uint8Array> {
  const download = page.waitForEvent('download');
  await page.getByTestId(button).click();
  return new Uint8Array(readFileSync((await (await download).path())!));
}

for (const mode of [
  { name: 'without zone.js', url: '/?report' },
  { name: 'with zone.js', url: '/?report&zone' },
]) {
  test(`fills the sales report from the mock API in a Web Worker, ${mode.name}`, async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(message.text());
    });
    const workers: string[] = [];
    page.on('worker', (worker) => workers.push(worker.url()));

    await page.goto(mode.url);
    await filled(page, 1);

    // The fill ran in the worker, and the editor shows the filled report.
    expect(workers).toHaveLength(1);
    expect(Number(await status(page).getAttribute('data-sales'))).toBeGreaterThan(0);
    await expect(pages(page).first()).toContainText('Comercial Exemplo Ltda.');
    await expect(pages(page).first()).toContainText('Período: 01/11/2026 a 30/11/2026');
    await expect(pages(page).first()).toContainText('Data: ');
    await expect(pages(page).first()).toContainText('000101');
    const last = await lastPage(page);
    await expect(last).toContainText('Total geral:');
    await expect(last).toContainText('Formas de pagamento');
    await pages(page).first().scrollIntoViewIfNeeded();
    await expect(pages(page).first()).not.toContainText('[CLIENTE]');
    await expect(pages(page).first()).not.toContainText('{{');

    // The button that loads other data fills the template again, in the same worker.
    await page.getByTestId('report-other-data').click();
    await filled(page, 2);
    await expect(pages(page).first()).toContainText('001101');
    await expect(pages(page).first()).not.toContainText('000101');
    expect(workers).toHaveLength(1);

    // The company and the period of the form go to the API.
    await page.getByTestId('report-company').selectOption('Distribuidora Horizonte Ltda.');
    await page.getByTestId('report-start').fill('2026-10-05');
    await page.getByTestId('report-end').fill('2026-10-10');
    await page.getByTestId('report-query').click();
    await filled(page, 3);
    await expect(pages(page).first()).toContainText('Distribuidora Horizonte Ltda.');
    await expect(pages(page).first()).toContainText('Período: 05/10/2026 a 10/10/2026');

    // A period with no sales (one Sunday) shows the message of `dx:unless:dias`.
    await page.getByTestId('report-start').fill('2026-11-01');
    await page.getByTestId('report-end').fill('2026-11-01');
    await page.getByTestId('report-query').click();
    await filled(page, 4);
    await expect(status(page)).toHaveAttribute('data-sales', '0');
    await expect(pages(page).first()).toContainText('Nenhuma venda no período.');

    // The form refuses a bad period, and the report stays.
    await page.getByTestId('report-end').fill('2026-10-01');
    await page.getByTestId('report-query').click();
    await expect(status(page)).toHaveText('A data final vem antes da data inicial.');
    await expect(status(page)).toHaveAttribute('data-fills', '4');

    // DOCX download: a valid package with the filled values and no `dx:` marker.
    await page.getByTestId('report-end').fill('2026-11-30');
    await page.getByTestId('report-query').click();
    await filled(page, 5);
    const docx = await downloaded(page, 'report-download-docx');
    const parts = unzipSync(docx);
    const body = strFromU8(parts['word/document.xml']!);
    expect(body).toContain('Total geral');
    expect(body).not.toContain('w:val="dx:');
    const header = Object.keys(parts)
      .filter((name) => /^word\/header\d*\.xml$/.test(name))
      .map((name) => strFromU8(parts[name]!))
      .join('');
    expect(header).toContain('Distribuidora Horizonte Ltda.');

    // PDF download: the worker exports the open report.
    const pdf = await downloaded(page, 'report-download-pdf');
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
    await expect(status(page)).toContainText('PDF gerado:');
    expect(workers).toHaveLength(1);

    expect(errors).toEqual([]);
  });
}
