// Browser tests for the "Report designer" example (`report-template-designer` task 7.1): the
// designer opens the sales template with its sample data and schema, the preview fills it in
// the report Web Worker, the template and the schema download, and "Novo modelo" opens a blank
// template.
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
