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

test('the Design and Preview switch is next to the last menu of the menu bar', async ({ page }) => {
  await page.goto('/?designer');
  await expect(band(page, 'dias')).toBeVisible({ timeout: 30_000 });
  const lastMenu = (await page
    .locator('.docx-ng-menu-bar .docx-menubar__trigger:visible')
    .last()
    .boundingBox())!;
  const modebar = (await page.getByTestId('docx-report-designer-modebar').boundingBox())!;
  const gap = modebar.x - (lastMenu.x + lastMenu.width);
  expect(gap).toBeGreaterThanOrEqual(0);
  expect(gap).toBeLessThan(24);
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

/** Drag the Fields pane entry `key` onto the client point `(x, y)` and release it there. */
async function dragField(page: Page, key: string, x: number, y: number): Promise<void> {
  const row = page
    .getByTestId('docx-report-fields-pane')
    .locator(`[role=treeitem][data-key="${key}"]`);
  await row.scrollIntoViewIfNeeded();
  const box = (await row.boundingBox())!;
  await page.mouse.move(box.x + 10, box.y + box.height / 2);
  await page.mouse.down();
  // Past the drag threshold, then onto the page.
  await page.mouse.move(box.x + 30, box.y + box.height / 2 + 10, { steps: 5 });
  await page.mouse.move(x, y, { steps: 10 });
  await expect(page.locator('[data-docx-field-drop-status]')).toBeHidden();
  await page.mouse.up();
}

/** The number of times `text` shows in the filled preview. */
async function previewCount(page: Page, text: string): Promise<number> {
  const preview = page.getByTestId('docx-report-designer-preview');
  const all = (await preview.locator('.docx-page').allTextContents()).join('\n');
  return all.split(text).length - 1;
}

async function previewCounts(page: Page, texts: readonly string[]): Promise<number[]> {
  await page.getByTestId('docx-report-designer-preview-switch').click();
  const preview = page.getByTestId('docx-report-designer-preview');
  await expect(preview.locator('.docx-page').first()).toContainText('Comercial Exemplo Ltda.', {
    timeout: 30_000,
  });
  const counts = await Promise.all(texts.map((text) => previewCount(page, text)));
  await page.getByTestId('docx-report-designer-design').click();
  await expect(preview).toHaveCount(0);
  return counts;
}

test('drags a header field, a field into a list band cell, and a list onto the page (report-designer-field-drag task 3.2)', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/?designer');
  await expect(band(page, 'vendas')).toBeVisible({ timeout: 30_000 });
  // The title, a payment term, and a payment form of the sample data.
  const texts = ['Vendas por data', 'À vista', 'Dinheiro'];
  const before = await previewCounts(page, texts);

  // A header field: open the header, then drop `title` at the start of the "Período" line.
  const periodo = designer(page).locator('[data-docx-hf] [data-paragraph-id]', {
    hasText: 'Período',
  });
  let box = (await periodo.first().boundingBox())!;
  await page.mouse.dblclick(box.x + 20, box.y + box.height / 2);
  box = (await periodo.first().boundingBox())!;
  await dragField(page, 'title', box.x + 1, box.y + box.height / 2);
  await page.keyboard.press('Escape');

  // A field into a list band cell: `PRAZO` at the end of the `VENDEDOR` cell of `vendas`.
  const vendedor = designer(page)
    .locator('.docx-page [data-paragraph-id]', { hasText: '[VENDEDOR]' })
    .first();
  const cell = (await vendedor
    .locator('xpath=ancestor::*[contains(@class,"docx-table-cell")][1]')
    .boundingBox())!;
  box = (await vendedor.boundingBox())!;
  // An entry drags only where it is available at the caret, so put the caret in the band first.
  await page.mouse.dblclick(cell.x + cell.width - 2, box.y + box.height / 2);
  await expect(
    page
      .getByTestId('docx-report-fields-pane')
      .locator('[role=treeitem][data-key="dias[].vendas[].PRAZO"]')
  ).not.toHaveAttribute('aria-disabled', 'true');
  await dragField(page, 'dias[].vendas[].PRAZO', cell.x + cell.width - 2, box.y + box.height / 2);

  // A list onto the empty last paragraph of the body: the list table dialog opens with it.
  const empty = designer(page)
    .locator('.docx-page [data-paragraph-id]:not([data-docx-hf] *)')
    .filter({ hasText: /^$/ })
    .last();
  box = (await empty.boundingBox())!;
  await dragField(page, 'formas', box.x + 5, box.y + box.height / 2);
  const dialog = page.getByTestId('docx-report-list-table-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog.getByTestId('docx-report-list-table-list')).toHaveValue('formas');
  for (const check of await dialog.getByTestId('docx-report-list-table-check').all()) {
    await check.check();
  }
  await dialog.getByTestId('docx-report-list-table-insert').click();
  await expect(dialog).toHaveCount(0);

  // The saved template holds the three new controls.
  const parts = unzipSync(await downloaded(page, 'designer-download-template'));
  const count = (part: string, tag: string) =>
    strFromU8(parts[part]!).split(`<w:tag w:val="${tag}"`).length - 1;
  const header = Object.keys(parts).find(
    (name) => /^word\/header\d+\.xml$/.test(name) && count(name, 'dx:field:company') > 0
  )!;
  expect(count(header, 'dx:field:title')).toBe(2);
  expect(count('word/document.xml', 'dx:field:PRAZO')).toBe(2);
  expect(count('word/document.xml', 'dx:list:formas')).toBe(2);
  await expect(page.getByTestId('designer-status')).toHaveAttribute('data-errors', '0');

  // Filled with the sample data, the report shows the title once more on each page, the term
  // of each sale, and the payment forms in a second table.
  const after = await previewCounts(page, texts);
  expect(after[0]).toBeGreaterThan(before[0]!);
  expect(after[1]).toBeGreaterThan(before[1]!);
  expect(after[2]).toBe(before[2]! * 2);
  expect(errors).toEqual([]);
});
