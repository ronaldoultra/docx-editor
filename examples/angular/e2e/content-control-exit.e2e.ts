// Browser tests for the trailing edge of an inline content control. A field that the report
// designer inserts at the end of a line must not keep the caret: a press to the right of it, or
// ArrowRight at its end, puts the caret after it, and the typed text lands outside it.
import { expect, test, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';

const sheet = (page: Page) =>
  page.getByTestId('docx-report-designer').locator('.docx-page').first();

/** The first body paragraph of the saved template, with the run and control properties left out. */
async function firstParagraph(page: Page): Promise<string> {
  const download = page.waitForEvent('download');
  await page.getByTestId('designer-download-template').click();
  const bytes = new Uint8Array(readFileSync((await (await download).path())!));
  const xml = strFromU8(unzipSync(bytes)['word/document.xml']!);
  const paragraph = /<w:p[ >].*?<\/w:p>/.exec(xml.slice(xml.indexOf('<w:body>')))![0];
  return paragraph
    .replace(/<w:(r|p|sdt)Pr>.*?<\/w:\1Pr>/g, '')
    .replace(/<w:p [^>]*>/, '<w:p>')
    .replace(/ xml:space="preserve"/g, '');
}

/** A blank template with "Hello " and a `company` field at the end of the first line. */
async function lineEndingInField(page: Page) {
  await page.goto('/?designer');
  await page.getByTestId('docx-report-fields-pane').waitFor({ timeout: 30_000 });
  await page.getByTestId('designer-new').click();
  await expect(page.getByTestId('designer-status')).toHaveText('Novo modelo.');
  const box = (await sheet(page).boundingBox())!;
  await page.mouse.click(box.x + 150, box.y + 110);
  await page.keyboard.type('Hello ');
  await page
    .getByTestId('docx-report-fields-pane')
    .locator('[role="treeitem"]', { hasText: 'company' })
    .first()
    .click();
  await expect(sheet(page)).toContainText('Click here to enter text.');
  return box;
}

const FIELD = (text: string) =>
  `<w:sdt><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
const RUN = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;

test('a press right of an empty field types after the field and keeps its prompt', async ({
  page,
}) => {
  const box = await lineEndingInField(page);
  await page.mouse.click(box.x + box.width - 120, box.y + 110);
  await page.keyboard.type('X');
  await expect(sheet(page)).toContainText('Click here to enter text.X');
  expect(await firstParagraph(page)).toBe(
    `<w:p>${RUN('Hello ')}${FIELD('Click here to enter text.')}${RUN('X')}</w:p>`
  );
});

test('ArrowRight at the end of a field leaves it, and ArrowLeft goes back in', async ({ page }) => {
  await lineEndingInField(page);
  await page.keyboard.type('abc');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.type('X');
  // Back over "X", the caret lands on the field's end, inside it.
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.type('d');
  await expect(sheet(page)).toContainText('abcdX');
  expect(await firstParagraph(page)).toBe(`<w:p>${RUN('Hello ')}${FIELD('abcd')}${RUN('X')}</w:p>`);
});

test('a press right of a filled field types after it', async ({ page }) => {
  const box = await lineEndingInField(page);
  await page.keyboard.type('abc');
  await page.mouse.click(box.x + box.width - 120, box.y + 110);
  await page.keyboard.type('X');
  await expect(sheet(page)).toContainText('abcX');
  expect(await firstParagraph(page)).toBe(`<w:p>${RUN('Hello ')}${FIELD('abc')}${RUN('X')}</w:p>`);
});

test('ArrowLeft after leaving a field with ArrowRight goes back inside it', async ({ page }) => {
  await lineEndingInField(page);
  await page.keyboard.type('abc');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.type('d');
  await expect(sheet(page)).toContainText('abcd');
  expect(await firstParagraph(page)).toBe(`<w:p>${RUN('Hello ')}${FIELD('abcd')}</w:p>`);
});
