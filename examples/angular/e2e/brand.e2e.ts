// Browser tests for the client standards of the example app: the **Cliente** select, the logo
// and the header of each standard, a heading color, a switch with undo, and a save and reopen.
import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const STANDARDS = [
  {
    id: 'lima-associados',
    name: 'Lima & Associados Advocacia',
    header: 'OAB/SP 12.345',
    primary: 'rgb(31, 42, 68)',
  },
  {
    id: 'clinica-aurora',
    name: 'Clínica Aurora',
    header: 'Rua das Flores, 100',
    primary: 'rgb(14, 124, 123)',
  },
  {
    id: 'construtora-horizonte',
    name: 'Construtora Horizonte',
    header: 'CNPJ 00.000.000/0001-00',
    primary: 'rgb(211, 84, 0)',
  },
] as const;

/** A DOCX with one `Heading1` paragraph and no styles part, so the brand writes the style. */
function headingDocx(): Buffer {
  return Buffer.from(
    zipSync({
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
          '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Relatório</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>Corpo do texto.</w:t></w:r></w:p>' +
          '</w:body></w:document>'
      ),
    })
  );
}

const header = (page: Page) => page.locator('docx-editor [data-docx-hf="header"]').first();
const logo = (page: Page, name: string) =>
  header(page).getByRole('img', { name: `Logotipo ${name}` });

async function newDocument(page: Page, client: string) {
  await page.getByTestId('client').selectOption(client);
  await page.getByRole('button', { name: 'Novo documento' }).click();
  await page.locator('.docx-page').first().waitFor();
}

/** Saves through the app's Salvar button and returns the saved bytes. */
async function save(page: Page): Promise<Uint8Array> {
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Salvar' }).click();
  return new Uint8Array(readFileSync(await (await download).path()));
}

/** The brand content control tags of the saved headers and footers. */
function brandTags(bytes: Uint8Array): string[] {
  const parts = unzipSync(bytes);
  return Object.keys(parts)
    .filter((name) => /^word\/(header|footer)\d*\.xml$/u.test(name))
    .flatMap((name) => strFromU8(parts[name]!).match(/docx-brand:[a-z0-9-]+/gu) ?? []);
}

async function waitForLogos(page: Page) {
  // The app fetches the logos at start; until then the brands have no logo.
  await page.waitForResponse((response) => response.url().includes('brands/construtora'));
}

for (const standard of STANDARDS) {
  test(`${standard.name}: the logo, the header text, and a heading color`, async ({ page }) => {
    const logos = waitForLogos(page);
    await page.goto('/');
    await logos;
    await newDocument(page, standard.id);
    await expect(logo(page, standard.name)).toBeVisible();
    await expect(header(page)).toContainText(standard.header);

    // A file without a brand opens with the selected standard, and its heading takes the color.
    await page.setInputFiles('input[type=file]', {
      name: 'relatorio.docx',
      mimeType: DOCX_MIME,
      buffer: headingDocx(),
    });
    const heading = page.locator('docx-editor [data-start]', { hasText: 'Relatório' }).first();
    await expect(heading).toBeVisible();
    await expect(logo(page, standard.name)).toBeVisible();
    await expect(heading).toHaveCSS('color', standard.primary);
  });
}

for (const mode of [
  { name: 'without zone.js', url: '/', status: 'sem zone.js' },
  { name: 'with zone.js', url: '/?zone', status: 'com zone.js' },
]) {
  test.describe(mode.name, () => {
    test('switching the client applies the standard, undo restores it, and save keeps it', async ({
      page,
    }) => {
      const logos = waitForLogos(page);
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
      await logos;
      await newDocument(page, 'clinica-aurora');
      await expect(logo(page, 'Clínica Aurora')).toBeVisible();

      await page.getByTestId('client').selectOption('construtora-horizonte');
      const horizonte = logo(page, 'Construtora Horizonte');
      await expect(horizonte).toBeVisible();
      await expect(logo(page, 'Clínica Aurora')).toHaveCount(0);
      // The Horizonte logo sits on the right of the page.
      const page0 = (await page.locator('.docx-page').first().boundingBox())!;
      const box = (await horizonte.boundingBox())!;
      expect(box.x + box.width / 2).toBeGreaterThan(page0.x + page0.width / 2);

      await page.locator('docx-editor [data-slot="history.undo"]').click();
      await expect(logo(page, 'Clínica Aurora')).toBeVisible();
      await expect(horizonte).toHaveCount(0);

      // The brand control follows the document, and a pick there sets the select. At this
      // width the design group is in the "⋯" panel.
      const trigger = page.locator('docx-editor [data-testid="docx-brand-trigger"]');
      if (!(await trigger.isVisible())) {
        await page
          .locator('docx-editor [data-testid="docx-toolbar"]')
          .getByRole('button', { name: 'Mais' })
          .click();
      }
      await expect(trigger).toContainText('Clínica Aurora');
      await trigger.click();
      await page.locator('[role="option"][data-brand-id="construtora-horizonte"]').click();
      await expect(page.getByTestId('client')).toHaveValue('construtora-horizonte');
      await expect(horizonte).toBeVisible();

      const saved = await save(page);
      expect(brandTags(saved)).toEqual([
        'docx-brand:construtora-horizonte',
        'docx-brand:construtora-horizonte',
      ]);
      await page.setInputFiles('input[type=file]', {
        name: 'salvo.docx',
        mimeType: DOCX_MIME,
        buffer: Buffer.from(saved),
      });
      await expect(page.getByTestId('status')).toContainText('última: load');
      await expect(horizonte).toBeVisible();
      await expect(header(page)).toContainText('CNPJ 00.000.000/0001-00');
    });
  });
}
