// Browser tests for the keywords pane of the example app. Each case runs twice: without
// zone.js (the default) and with zone.js (`?zone`).
import { expect, test, type Page } from '@playwright/test';
import { strToU8, zipSync } from 'fflate';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

/** A DOCX whose first paragraph holds `{{ person }}`, and whose second holds `{{person}}`. */
function keywordsDocx(): Buffer {
  const paragraph = (text: string) =>
    `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const bytes = zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>` +
        paragraph('Prezado {{ person }},') +
        paragraph('Assinado: {{person}}') +
        '</w:body></w:document>'
    ),
  });
  return Buffer.from(bytes);
}

async function open(page: Page) {
  await page.setInputFiles('input[type=file]', {
    name: 'palavras-chave.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    buffer: keywordsDocx(),
  });
  await page.locator('.docx-page').first().waitFor();
  await expect(page.getByTestId('status')).toContainText('última: load');
}

// The `insert` group is pinned, so the Keywords button stays on the bar at every width. A narrow
// viewport checks this.
test.use({ viewport: { width: 1024, height: 900 } });

for (const mode of [
  { name: 'without zone.js', url: '/', status: 'sem zone.js' },
  { name: 'with zone.js', url: '/?zone', status: 'com zone.js' },
]) {
  test.describe(mode.name, () => {
    test('Insert > Keywords and the toolbar button open and close the pane', async ({ page }) => {
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
      await open(page);
      const pane = page.locator('docx-editor docx-keywords-panel');
      const toolbarButton = page.locator(
        'docx-editor [data-testid="docx-toolbar"] [data-slot="insert.keywords"]'
      );
      // The pane starts closed.
      await expect(pane).toHaveCount(0);
      await expect(toolbarButton).toHaveAttribute('aria-pressed', 'false');

      await page.locator('docx-editor [data-menu="insert"] .docx-menubar__trigger').click();
      await page.locator('[role^="menuitem"][data-slot="insert.keywords"]').click();
      await expect(pane).toHaveCount(1);
      await expect(toolbarButton).toHaveAttribute('aria-pressed', 'true');

      await toolbarButton.click();
      await expect(pane).toHaveCount(0);
      await expect(toolbarButton).toHaveAttribute('aria-pressed', 'false');
      await toolbarButton.click();
      await expect(pane).toHaveCount(1);
    });

    test('replaces {{ person }} with the service record value, and one undo restores it', async ({
      page,
    }) => {
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
      await open(page);
      await page.locator('docx-editor [data-slot="insert.keywords"]').first().click();

      const pages = page.locator('docx-editor .docx-page');
      const row = page.locator('docx-editor .docx-keywords__row[data-keyword="person"]');
      await expect(row.locator('[data-docx-keywords-count]')).toHaveText('2×');
      // The host keys that the document does not contain show as not found.
      await expect(
        page.locator(
          'docx-editor .docx-keywords__row[data-keyword="company"] [data-docx-keywords-count]'
        )
      ).toHaveText('Não encontrada');
      // The placeholders are marked on the page while the pane is open. One placeholder can
      // paint more than one rect, so count only that marks exist.
      const marks = page.locator(
        'docx-editor [data-highlight-set="docx-keywords-pane"] .docx-text-highlight'
      );
      await expect.poll(() => marks.count()).toBeGreaterThan(0);

      // The service record fills the value field.
      const value = page.getByRole('textbox', { name: 'Valor de Cliente' });
      await expect(value).toHaveValue('João');
      await page.getByRole('button', { name: 'Substituir palavras-chave' }).click();

      await expect(page.locator('docx-editor [data-docx-keywords-summary]')).toContainText(
        '2 substituídas'
      );
      await expect(pages.first()).toContainText('Prezado João,');
      await expect(pages.first()).toContainText('Assinado: João');
      await expect(pages.first()).not.toContainText('{{');
      await expect(row.locator('[data-docx-keywords-count]')).toHaveText('2× substituída');

      await page.locator('docx-editor [data-slot="history.undo"]').click();
      await expect(pages.first()).toContainText('Prezado {{ person }},');
      await expect(pages.first()).toContainText('Assinado: {{person}}');
      await expect(pages.first()).not.toContainText('João');
      await expect(row.locator('[data-docx-keywords-count]')).toHaveText('2×');

      // Closing the pane removes it and its marks.
      await page.locator('docx-editor [data-docx-keywords-close]').click();
      await expect(page.locator('docx-editor docx-keywords-panel')).toHaveCount(0);
      await expect(marks).toHaveCount(0);
    });

    test('the replace button toggles between the values and the placeholders', async ({ page }) => {
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
      await open(page);
      await page.locator('docx-editor [data-slot="insert.keywords"]').first().click();

      const pages = page.locator('docx-editor .docx-page');
      const toggle = page.locator('docx-editor [data-docx-keywords-replace]');
      const summary = page.locator('docx-editor [data-docx-keywords-summary]');
      await expect(toggle).toHaveText('Substituir palavras-chave');

      await toggle.click();
      await expect(pages.first()).toContainText('Prezado João,');
      await expect(pages.first()).toContainText('Assinado: João');
      await expect(toggle).toHaveText('Voltar às palavras-chave');
      await expect(toggle).toHaveAttribute('data-mode', 'values');

      // The restore puts back each placeholder as the document held it.
      await toggle.click();
      await expect(summary).toContainText('2 restauradas');
      await expect(pages.first()).toContainText('Prezado {{ person }},');
      await expect(pages.first()).toContainText('Assinado: {{person}}');
      await expect(pages.first()).not.toContainText('João');
      await expect(toggle).toHaveText('Substituir palavras-chave');
      await expect(page.getByRole('textbox', { name: 'Valor de Cliente' })).toHaveValue('João');

      await toggle.click();
      await expect(pages.first()).toContainText('Prezado João,');
      await expect(toggle).toHaveText('Voltar às palavras-chave');

      // One undo removes only the last replacement.
      await page.locator('docx-editor [data-slot="history.undo"]').click();
      await expect(pages.first()).toContainText('Prezado {{ person }},');
      await expect(pages.first()).toContainText('Assinado: {{person}}');
      await expect(toggle).toHaveText('Substituir palavras-chave');
    });
  });
}
