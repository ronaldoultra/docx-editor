// Browser tests for the "Report designer" example (`report-template-designer` task 7.1): the
// designer opens the sales template with its sample data and schema, the preview fills it in
// the report Web Worker, the template and the schema download, and "Novo modelo" opens a blank
// template. The "Modelo" list opens the other samples, and "Baixar PDF" exports the filled
// report.
import { expect, test, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';

const designer = (page: Page) => page.getByTestId('docx-report-designer');
const structure = (page: Page) => page.getByTestId('docx-report-structure-pane');
const band = (page: Page, path: string) =>
  structure(page).locator(`[role="treeitem"][data-kind="list"][data-path="${path}"]`);

async function downloaded(page: Page, button: string): Promise<Uint8Array> {
  const download = page.waitForEvent('download');
  await page.getByTestId(button).click();
  return new Uint8Array(readFileSync((await (await download).path())!));
}

for (const mode of [
  { name: 'without zone.js', url: '/?designer' },
  { name: 'with zone.js', url: '/?designer&zone' },
]) {
  test(`designs, previews, and saves the sales template, ${mode.name}`, async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(message.text());
    });
    const workers: string[] = [];
    page.on('worker', (worker) => workers.push(worker.url()));

    await page.goto(mode.url);

    // The designer shows the nested bands of the template in the Structure pane, and the
    // design view paints the marker labels on the pages.
    await expect(band(page, 'dias')).toBeVisible({ timeout: 30_000 });
    await expect(band(page, 'vendas')).toBeVisible();
    await expect(band(page, 'produtos')).toBeVisible();
    await expect(designer(page).locator('.docx-page [data-docx-marker]').first()).toBeAttached();
    await expect(page.getByTestId('docx-report-fields-pane')).toContainText('company');

    // Preview fills the template with the sample data in the report worker, read-only.
    await page.getByTestId('docx-report-designer-preview-switch').click();
    const preview = page.getByTestId('docx-report-designer-preview');
    await expect(preview.locator('.docx-page').first()).toContainText('Comercial Exemplo Ltda.', {
      timeout: 30_000,
    });
    await expect(preview.locator('.docx-page').first()).not.toContainText('{{');
    expect(workers).toHaveLength(1);
    await expect(structure(page)).toHaveCount(0);

    // Design view comes back with the same markers.
    await page.getByTestId('docx-report-designer-design').click();
    await expect(preview).toHaveCount(0);
    await expect(band(page, 'produtos')).toBeVisible();

    // The template downloads with its `dx:` controls, and the schema as JSON.
    const docx = await downloaded(page, 'designer-download-template');
    const body = strFromU8(unzipSync(docx)['word/document.xml']!);
    expect(body).toContain('w:val="dx:list:dias"');
    await expect(page.getByTestId('designer-status')).toHaveAttribute('data-errors', '0');
    const schema = JSON.parse(
      new TextDecoder().decode(await downloaded(page, 'designer-download-schema'))
    ) as { version: number; fields: Record<string, unknown> };
    expect(schema.version).toBe(1);
    expect(Object.keys(schema.fields)).toContain('company');

    // "Novo modelo" opens a blank template. The fields of the sample data stay.
    await page.getByTestId('designer-new').click();
    await expect(structure(page).locator('[role="treeitem"]')).toHaveCount(0);
    await expect(page.getByTestId('docx-report-fields-pane')).toContainText('company');

    // "Modelo de exemplo" opens the sales template again.
    await page.getByTestId('designer-sample').click();
    await expect(band(page, 'dias')).toBeVisible();

    expect(errors).toEqual([]);
  });
}

test('opens the other sample templates from the "Modelo" list', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  await page.goto('/?designer');
  await expect(band(page, 'dias')).toBeVisible({ timeout: 30_000 });

  for (const sample of [
    { id: 'sales-report', list: 'formaCondicao', text: 'Relatório de Vendas' },
    { id: 'sales-simplified', list: 'vendas', text: 'Total de Registros de Vendas' },
  ]) {
    await page.getByTestId('designer-model').selectOption(sample.id);
    await expect(band(page, sample.list)).toBeVisible({ timeout: 30_000 });
    await page.getByTestId('docx-report-designer-preview-switch').click();
    const preview = page.getByTestId('docx-report-designer-preview');
    await expect(preview.locator('.docx-page').first()).toContainText(sample.text, {
      timeout: 30_000,
    });
    await page.getByTestId('docx-report-designer-design').click();
    await expect(preview).toHaveCount(0);

    // "Baixar PDF" fills the template with the sample data and exports the PDF in the worker.
    const pdf = await downloaded(page, 'designer-download-pdf');
    expect(strFromU8(pdf.subarray(0, 5))).toBe('%PDF-');
    await expect(page.getByTestId('designer-status')).toContainText('PDF gerado');
  }

  // "Modelo de exemplo" opens the picked sample again.
  await page.getByTestId('designer-new').click();
  await expect(structure(page).locator('[role="treeitem"]')).toHaveCount(0);
  await page.getByTestId('designer-sample').click();
  await expect(band(page, 'vendas')).toBeVisible();

  expect(errors).toEqual([]);
});

test('Backspace on the selected rows of a list band deletes the list', async ({ page }) => {
  await page.goto('/?designer');
  await expect(band(page, 'produtos')).toBeVisible({ timeout: 30_000 });

  // Drag across the one row of the `produtos` band, from its first cell to its last.
  const first = designer(page)
    .locator('.docx-page [data-paragraph-id]', { hasText: '[CODIGO]' })
    .first();
  const box = (await first.boundingBox())!;
  await page.mouse.move(box.x + 1, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + 600, box.y + box.height / 2, { steps: 10 });
  await page.mouse.up();
  await page.keyboard.press('Backspace');

  await expect(band(page, 'produtos')).toHaveCount(0);
  await expect(band(page, 'vendas')).toBeVisible();
  await expect(designer(page).locator('.docx-page').first()).not.toContainText('[CODIGO]');
});

test('a Fields pane drag to the bottom edge of the pages scrolls them', async ({ page }) => {
  await page.goto('/?designer');
  const pane = page.getByTestId('docx-report-fields-pane');
  await expect(pane).toContainText('company', { timeout: 30_000 });
  const scroller = designer(page).locator('docx-editor-viewport').first();
  expect(await scroller.evaluate((element) => element.scrollTop)).toBe(0);

  const row = (await pane.locator('[role=treeitem][data-key="company"]').boundingBox())!;
  const pages = (await scroller.boundingBox())!;
  await page.mouse.move(row.x + 10, row.y + row.height / 2);
  await page.mouse.down();
  // Past the drag threshold, then onto the pages, then near their bottom edge, and hold.
  await page.mouse.move(row.x + 30, row.y + row.height / 2 + 10, { steps: 5 });
  await page.mouse.move(pages.x + pages.width / 2, pages.y + pages.height - 4, { steps: 10 });
  await expect(page.locator('.cdk-drag-preview')).toHaveCount(1);
  await expect.poll(() => scroller.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
  await page.mouse.up();
});
