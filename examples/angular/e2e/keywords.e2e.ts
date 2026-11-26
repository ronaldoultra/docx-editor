// Browser tests for the "Palavras-chave" panel of the example app. Each case runs twice: without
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

for (const mode of [
  { name: 'without zone.js', url: '/', status: 'sem zone.js' },
  { name: 'with zone.js', url: '/?zone', status: 'com zone.js' },
]) {
  test.describe(mode.name, () => {
    test('replaces {{ person }} with JOÃO, and one undo restores it', async ({ page }) => {
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
      await open(page);
      // The panel starts closed. Open it with its toolbar button.
      const toggle = page.getByTestId('keywords-toggle');
      await expect(page.locator('app-keywords-panel')).toHaveCount(0);
      await toggle.click();
      await expect(toggle).toHaveAttribute('aria-expanded', 'true');

      const pages = page.locator('docx-editor .docx-page');
      const row = page.locator('app-keywords-panel [data-keyword="person"]');
      await expect(row).toContainText('2×');
      // Each placeholder is marked on the page.
      const marks = page.locator(
        'docx-editor [data-highlight-set="keywordsPanel"] .docx-text-highlight'
      );
      await expect(marks).toHaveCount(2);

      await page.getByRole('textbox', { name: 'Valor de person' }).fill('JOÃO');
      await page.getByRole('button', { name: 'Substituir palavras-chave' }).click();

      await expect(page.getByTestId('keywords-summary')).toHaveText('2 substituídas');
      await expect(pages.first()).toContainText('Prezado JOÃO,');
      await expect(pages.first()).toContainText('Assinado: JOÃO');
      await expect(pages.first()).not.toContainText('{{');
      await expect(row).toHaveCount(0);

      await page.locator('docx-editor [data-slot="history.undo"]').click();
      await expect(pages.first()).toContainText('Prezado {{ person }},');
      await expect(pages.first()).toContainText('Assinado: {{person}}');
      await expect(pages.first()).not.toContainText('JOÃO');
      await expect(row).toContainText('2×');

      // Closing the panel removes it and its marks.
      await toggle.click();
      await expect(page.locator('app-keywords-panel')).toHaveCount(0);
      await expect(marks).toHaveCount(0);
    });
  });
}
