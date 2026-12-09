// Browser tests for the review pane in the example app: a suggested edit gets a card that accepts
// it, and a comment thread goes through reply, resolve, and delete. The packaged editor and the
// composed variant (`?composed`) both mount the pane.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const SAMPLE = fileURLToPath(new URL('./fixtures/sample.docx', import.meta.url));
const HEADING = '/word/document.xml#0.0.0';
const SECOND = '/word/document.xml#0.0.1';

/** The painted text of one paragraph, read from the engine's text runs. */
function paragraphText(page: Page, id: string): Promise<string> {
  return page.evaluate(
    (paragraphId) =>
      [...document.querySelectorAll(`[data-paragraph-id="${paragraphId}"][data-start]`)]
        .map((node) => node.textContent ?? '')
        .join(''),
    id
  );
}

async function open(page: Page) {
  await page.setInputFiles('input[type=file]', SAMPLE);
  await page.locator('.docx-page').first().waitFor();
  await expect(page.getByTestId('status')).toContainText('última: load');
}

/** Saves through the app's Salvar button and returns the saved parts. */
async function savedParts(page: Page): Promise<Record<string, string>> {
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Salvar' }).click();
  const parts = unzipSync(new Uint8Array(readFileSync(await (await download).path())));
  return Object.fromEntries(Object.entries(parts).map(([name, bytes]) => [name, strFromU8(bytes)]));
}

/** Puts the caret at the start of a paragraph by clicking its first text run. */
async function caretAtStart(page: Page, id: string) {
  await page.locator(`[data-paragraph-id="${id}"][data-start="0"]`).first().click();
  await page.keyboard.press('Home');
}

/** The review pane, opened through the comments toggle when it is closed. */
async function openPane(page: Page, toggle: Locator): Promise<Locator> {
  const pane = page.getByTestId('docx-review-pane');
  await expect(pane).toHaveCount(1);
  // The engine can open the pane by itself while the document settles, so check again after
  // each click instead of trusting one read.
  await expect(async () => {
    if ((await pane.getAttribute('data-open')) === null) await toggle.click();
    await expect(pane).toHaveAttribute('data-open', '', { timeout: 1000 });
  }).toPass();
  return pane;
}

/** Type a suggested insertion, then accept it from its card. */
async function suggestAndAccept(page: Page, pane: Locator) {
  await caretAtStart(page, HEADING);
  await page.keyboard.type('Proposta ');
  await expect.poll(() => paragraphText(page, HEADING)).toBe('Proposta DOCX-EDITOR.DEV');

  const card = pane.locator('[data-testid="review-card"][data-kind="insert"]');
  await expect(card).toHaveCount(1);
  await expect(card).toContainText('Proposta');
  await expect(card.locator('.docx-review__author')).toHaveText('Exemplo Angular');

  await card.getByTestId('review-accept').click();
  await expect(card).toHaveCount(0);
  await expect.poll(() => paragraphText(page, HEADING)).toBe('Proposta DOCX-EDITOR.DEV');
}

/** Write a comment in the open draft card and save it. */
async function saveDraft(pane: Locator, text: string) {
  const draft = pane.getByTestId('review-draft');
  await expect(draft).toBeVisible();
  const input = draft.getByTestId('review-composer-input');
  await expect(input).toBeFocused();
  await input.fill(text);
  await draft.getByTestId('review-composer-submit').click();
  await expect(draft).toHaveCount(0);
}

/** Reply to, resolve, and delete the one comment card of the pane. */
async function replyResolveDelete(page: Page, pane: Locator) {
  const card = pane.locator('[data-testid="review-card"][data-kind="comment"]');
  await expect(card).toHaveCount(1);
  await expect(card.locator('.docx-review__text').first()).toHaveText('Primeiro comentário');

  await card.getByTestId('review-reply').click();
  await card.getByTestId('review-composer-input').fill('Uma resposta');
  await card.getByTestId('review-composer-submit').click();
  await expect(card.locator('.docx-review__reply .docx-review__text')).toHaveText('Uma resposta');

  await card.getByTestId('review-resolve').click();
  await expect(card).toHaveAttribute('data-resolved', '');

  await card.getByTestId('review-delete-comment').click();
  await card.getByTestId('review-delete-confirm-button').click();
  await expect(card).toHaveCount(0);
  const parts = await savedParts(page);
  expect(Object.values(parts).join('')).not.toContain('Primeiro comentário');
}

test.describe('review pane', () => {
  const errors: string[] = [];

  test.beforeEach(({ page }) => {
    errors.length = 0;
    page.on('pageerror', (error) => errors.push(error.message));
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(message.text());
    });
  });

  test.afterEach(() => {
    expect(errors).toEqual([]);
  });

  test('the packaged editor accepts a suggested edit from its card', async ({ page }) => {
    await page.goto('/');
    await open(page);
    const toolbar = page.locator('docx-editor [data-testid="docx-toolbar"]');
    await toolbar.locator('[data-slot="review.editingMode"] button').click();
    await page.getByRole('menuitemradio', { name: /Sugestão/i }).click();
    const pane = await openPane(page, toolbar.locator('[data-slot="review.comments"]'));

    await suggestAndAccept(page, pane);
    const xml = (await savedParts(page))['word/document.xml']!;
    expect(xml).toContain('Proposta');
    expect(xml).not.toContain('<w:ins ');
  });

  test('the packaged editor adds, replies to, resolves, and deletes a comment', async ({
    page,
  }) => {
    await page.goto('/');
    await open(page);
    const toolbar = page.locator('docx-editor [data-testid="docx-toolbar"]');
    const pane = await openPane(page, toolbar.locator('[data-slot="review.comments"]'));

    const word = page.locator(`[data-paragraph-id="${SECOND}"][data-start="0"]`).first();
    await word.dblclick();
    await word.click({ button: 'right' });
    const menu = page.locator('[role="menu"].docx-contextmenu');
    await menu.locator('[data-slot="review.addComment"]').click();
    await expect(menu).toHaveCount(0);

    await saveDraft(pane, 'Primeiro comentário');
    const comments = (await savedParts(page))['word/comments.xml'] ?? '';
    expect(comments).toContain('Primeiro comentário');
    await replyResolveDelete(page, pane);
  });

  test('the composed variant mounts the pane with the same flow', async ({ page }) => {
    await page.goto('/?composed');
    await open(page);
    await expect(page.getByTestId('status')).toContainText('pronto');
    const bar = page.locator('app-format-bar');
    const pane = await openPane(page, bar.locator('[data-slot="review.comments"]'));

    await page.getByTestId('composed-mode').selectOption('suggesting');
    await suggestAndAccept(page, pane);

    await page.getByTestId('composed-mode').selectOption('edit');
    await page.locator(`[data-paragraph-id="${SECOND}"][data-start="0"]`).first().dblclick();
    await bar.locator('[data-slot="review.addComment"]').click();
    await saveDraft(pane, 'Primeiro comentário');
    await replyResolveDelete(page, pane);
  });
});
