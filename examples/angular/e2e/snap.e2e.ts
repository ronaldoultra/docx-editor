// Browser test for the alignment guides of the example app: two text blocks dropped in text box
// mode, then a move of the second box near the top of the first. The move snaps, so after the
// release both boxes have the same top.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const TABLE = fileURLToPath(new URL('./fixtures/table-cell-selection-drag.docx', import.meta.url));
const CARD = 'docx-editor [data-docx-text-block-card][data-block-id="solicitante"]';
const FRAME = 'docx-editor .docx-image-selection-overlay__frame';
const GUIDE = 'docx-editor .docx-snap-guides__line';

async function open(page: Page, file: string) {
  await page.setInputFiles('input[type=file]', file);
  await page.locator('.docx-page').first().waitFor();
  await expect(page.getByTestId('status')).toContainText('última: load');
  await page.locator('docx-editor [data-docx-text-blocks-toggle]').click();
  const pane = page.locator('docx-editor docx-editor-text-blocks');
  await expect(pane).toHaveAttribute('data-open', 'true');
  await pane.getByRole('radio', { name: 'Caixa de texto' }).click();
}

async function savedDocumentXml(page: Page): Promise<string> {
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Salvar', exact: true }).click();
  const parts = unzipSync(new Uint8Array(readFileSync(await (await download).path())));
  return strFromU8(parts['word/document.xml']!);
}

async function centerOf(locator: Locator): Promise<{ x: number; y: number }> {
  const box = (await locator.boundingBox())!;
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
}

/** Drags the card to `point` in steps, so CDK reports each pointer move, and drops it. */
async function dropCard(page: Page, point: { x: number; y: number }) {
  const start = await centerOf(page.locator(CARD));
  await page.mouse.move(start.x, start.y);
  await page.mouse.down();
  await page.mouse.move(start.x - 10, start.y + 10, { steps: 5 });
  await page.mouse.move(point.x, point.y, { steps: 12 });
  await page.mouse.up();
}

/** The margin-relative vertical offsets of the anchored drawings in the saved file, in EMU. */
function verticalOffsets(xml: string): number[] {
  return [...xml.matchAll(/<wp:positionV relativeFrom="margin"><wp:posOffset>(-?\d+)</g)].map(
    (match) => Number(match[1])
  );
}

for (const mode of [
  { name: 'without zone.js', url: '/', status: 'sem zone.js' },
  { name: 'with zone.js', url: '/?zone', status: 'com zone.js' },
]) {
  test.describe(mode.name, () => {
    const errors: string[] = [];

    test.beforeEach(async ({ page }) => {
      errors.length = 0;
      page.on('pageerror', (error) => errors.push(error.message));
      page.on('console', (message) => {
        if (message.type() === 'error') errors.push(message.text());
      });
      await page.goto(mode.url);
      await expect(page.getByTestId('status')).toContainText(mode.status);
    });

    test.afterEach(() => {
      expect(errors).toEqual([]);
    });

    test('a box moved near the top of another box takes the same top', async ({ page }) => {
      await open(page, TABLE);
      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      const line = (await closing.boundingBox())!;
      const textBoxes = page.locator('docx-editor .docx-drawing-textbox-content');

      // Two boxes at the same height: one at the line start, one 300 px to the right.
      await dropCard(page, { x: line.x + 10, y: line.y + line.height / 2 });
      await expect(textBoxes).toHaveCount(1);
      await page.keyboard.press('Escape');
      // The first drop can scroll the pages, so the second drop goes at the top of the first box.
      const placed = (await textBoxes.first().boundingBox())!;
      await dropCard(page, { x: placed.x + 300, y: placed.y + 2 });
      await expect(textBoxes).toHaveCount(2);

      // Each box shows its frame while the caret is in its text.
      const frame = page.locator(FRAME);
      const frameOf = async (index: number) => {
        const content = (await textBoxes.nth(index).boundingBox())!;
        await textBoxes.nth(index).click();
        // Wait until the frame is around the clicked box, not the box selected before.
        await expect
          .poll(async () => {
            const box = await frame.boundingBox();
            return (
              !!box && box.x <= content.x + 1 && box.x + box.width >= content.x + content.width - 1
            );
          })
          .toBe(true);
        return (await frame.boundingBox())!;
      };
      /** Press the top border of the frame, away from the resize handles, and move by `dy`. */
      const moveBy = async (box: { x: number; y: number; width: number }, dy: number) => {
        const at = { x: box.x + box.width / 4, y: box.y + 1 };
        await page.mouse.move(at.x, at.y);
        await page.mouse.down();
        await page.mouse.move(at.x, at.y + dy, { steps: 10 });
      };

      // Move the second box 80 px down, away from the first box.
      await moveBy(await frameOf(1), 80);
      await page.mouse.up();
      await expect(page.locator(GUIDE)).toHaveCount(0);
      let saved = verticalOffsets(await savedDocumentXml(page));
      expect(saved).toHaveLength(2);
      expect(Math.abs(saved[0]! - saved[1]!)).toBeGreaterThan(30 * 12_700);

      // Move it back to 3 px under the top of the first box: it snaps to that top.
      const first = await frameOf(0);
      const second = await frameOf(1);
      await moveBy(second, first.y + 3 - second.y);
      await expect(page.locator(`${GUIDE}[data-axis="y"][data-kind="object"]`)).toHaveCount(1);
      await page.mouse.up();
      await expect(page.locator(GUIDE)).toHaveCount(0);

      saved = verticalOffsets(await savedDocumentXml(page));
      expect(saved).toHaveLength(2);
      expect(saved[0]).toBe(saved[1]);
    });
  });
}
