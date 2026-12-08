// Browser test for a field in a new text box (`report-designer-textbox-fields` task 4.2): in
// "Caixa de texto" mode of the Fields pane, a `company` drag near a column line shows the planned
// box and a grid guide, and the drop inserts a box that lines up with a painted line and holds
// the field. The preview shows the company name in full in the box, and the saved template has
// unique `wp:docPr` ids.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';

const designer = (page: Page) => page.getByTestId('docx-report-designer');
const fieldsPane = (page: Page) => page.getByTestId('docx-report-fields-pane');
const firstPage = (page: Page) => designer(page).locator('.docx-page').first();
const BOX = '.docx-drawing-textbox';
const GHOST = '[data-docx-snap-ghost]';
const GRID_GUIDE = '.docx-snap-guides__line[data-axis="x"][data-kind="grid"]';
const COMPANY = 'Comercial Exemplo Ltda.';

// A wide window keeps the Fields pane, the page, and its column lines on the screen.
test.use({ viewport: { width: 1920, height: 1080 } });

async function downloaded(page: Page, button: string): Promise<Uint8Array> {
  const download = page.waitForEvent('download');
  await page.getByTestId(button).click();
  return new Uint8Array(readFileSync((await (await download).path())!));
}

/** The screen x of the painted column lines of the first page. */
async function gridLines(page: Page): Promise<number[]> {
  return firstPage(page)
    .locator('.docx-column-grid-column')
    .evaluateAll((lines) => lines.map((line) => line.getBoundingClientRect().x));
}

/** The left edge, the center, and the right edge of an element, in screen pixels. */
async function edges(element: Locator): Promise<number[]> {
  return element.evaluate((node) => {
    const rect = node.getBoundingClientRect();
    return [rect.left, rect.left + rect.width / 2, rect.right];
  });
}

/** The distance from the nearest of `points` to the nearest of `lines`. */
function gap(points: readonly number[], lines: readonly number[]): number {
  return Math.min(...points.flatMap((point) => lines.map((line) => Math.abs(point - line))));
}

/**
 * Hold the Fields pane entry `key` past the drag threshold, then move it to the client point
 * `(x, y)`. The caller releases it.
 */
async function holdField(page: Page, key: string, x: number, y: number): Promise<void> {
  const row = fieldsPane(page).locator(`[role=treeitem][data-key="${key}"]`);
  await row.scrollIntoViewIfNeeded();
  const box = (await row.boundingBox())!;
  await page.mouse.move(box.x + 10, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + 30, box.y + box.height / 2 + 10, { steps: 5 });
  await page.mouse.move(x, y, { steps: 12 });
}

test('drops a field in a new text box on the design grid (report-designer-textbox-fields task 4.2)', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  await page.goto('/?designer');
  const structure = page.getByTestId('docx-report-structure-pane');
  await expect(structure.locator('[role="treeitem"]').first()).toBeVisible({ timeout: 30_000 });

  // A blank template keeps tables and other boxes away from the drop. The sample data stays.
  await page.getByTestId('designer-new').click();
  await expect(structure.locator('[role="treeitem"]')).toHaveCount(0);
  await expect(fieldsPane(page)).toContainText('company');

  // Format > Grid shows the column grid, and the design editor snaps to it.
  await designer(page).getByRole('menuitem', { name: 'Formatar', exact: true }).click();
  await page.getByTestId('docx-report-designer-grid').click();
  await expect(firstPage(page).locator('.docx-column-grid')).toHaveCount(1);

  // The Fields pane puts a dropped value in a new text box.
  const textBox = fieldsPane(page).getByRole('radio', { name: 'Caixa de texto' });
  await textBox.click();
  await expect(textBox).toHaveAttribute('aria-checked', 'true');

  // Hold `company` 3 px to the right of a column start in the body, away from the left margin.
  const lines = await gridLines(page);
  const sheet = (await firstPage(page).boundingBox())!;
  const target = lines.slice(2).find((line) => line > sheet.x + sheet.width / 3)!;
  expect(target).toBeDefined();
  await holdField(page, 'company', target + 3, sheet.y + 200);

  // While the entry drags, the planned box and one grid guide on a painted line show.
  const ghost = designer(page).locator(GHOST);
  await expect(ghost).toHaveCount(1);
  const guides = designer(page).locator(GRID_GUIDE);
  await expect(guides.first()).toBeVisible();
  const guide = await guides.first().evaluate((element) => {
    const rect = element.getBoundingClientRect();
    return rect.left + rect.width / 2;
  });
  expect(gap([guide], lines)).toBeLessThan(1);
  expect(gap(await edges(ghost), lines)).toBeLessThan(1);
  await page.mouse.up();
  await expect(ghost).toHaveCount(0);

  // The drop inserts one box. An edge or the center of the box is on a painted line.
  const box = designer(page).locator(BOX);
  await expect(box).toHaveCount(1);
  await expect.poll(async () => gap(await edges(box), lines)).toBeLessThan(1);

  // A second box, with `title`, lower on the page, gives the saved template a second drawing.
  // The drop puts the caret in the new box, where a drag outside the box finds no position, so
  // Escape leaves the box first. The pages can scroll, so measure the page again.
  await page.keyboard.press('Escape');
  const moved = (await firstPage(page).boundingBox())!;
  await holdField(page, 'title', target + 3 + moved.x - sheet.x, moved.y + 420);
  await expect(ghost).toHaveCount(1);
  await page.mouse.up();
  await expect(box).toHaveCount(2);

  // The blank template has one empty paragraph at the top of the page. Each box still goes
  // where the pointer was, in the empty part of the page, not at the line of that paragraph.
  const tops = await box.evaluateAll((nodes) =>
    nodes.map((node) => node.getBoundingClientRect().top).sort((a, b) => a - b)
  );
  // The snap can move a box by a few pixels.
  expect(Math.abs(tops[1]! - tops[0]! - 220)).toBeLessThan(8);
  const pageTop = (await firstPage(page).boundingBox())!.y;
  expect(Math.abs(tops[1]! - (pageTop + 420))).toBeLessThan(8);

  // The saved template holds each field in its text box, and each `wp:docPr` id is unique.
  const parts = unzipSync(await downloaded(page, 'designer-download-template'));
  const body = strFromU8(parts['word/document.xml']!);
  const boxes = body.match(/<w:txbxContent\b[\s\S]*?<\/w:txbxContent>/g) ?? [];
  const fieldOf = (content: string) => /w:val="dx:field:(\w+)"/.exec(content)?.[1];
  expect(new Set(boxes.map(fieldOf))).toEqual(new Set(['company', 'title']));
  const ids = Object.entries(parts)
    .filter(([name]) => /^word\/.*\.xml$/.test(name))
    .flatMap(([, bytes]) => [...strFromU8(bytes).matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)])
    .map((match) => match[1]);
  expect(ids.length).toBe(2);
  expect(new Set(ids).size).toBe(ids.length);
  await expect(page.getByTestId('designer-status')).toHaveAttribute('data-errors', '0');

  // The preview fills the box with the company name. The text stays inside the box.
  await page.getByTestId('docx-report-designer-preview-switch').click();
  const preview = page.getByTestId('docx-report-designer-preview');
  await expect(preview.locator(BOX)).toHaveCount(2, { timeout: 30_000 });
  const filled = preview.locator(BOX).filter({ hasText: COMPANY });
  await expect(filled).toHaveCount(1);
  const overflow = await filled.evaluate((element) => {
    const frame = element.getBoundingClientRect();
    const range = element.ownerDocument.createRange();
    range.selectNodeContents(element);
    const text = range.getBoundingClientRect();
    return Math.max(
      frame.left - text.left,
      text.right - frame.right,
      frame.top - text.top,
      text.bottom - frame.bottom
    );
  });
  expect(overflow).toBeLessThan(1);
  await page.getByTestId('docx-report-designer-design').click();
  await expect(preview).toHaveCount(0);

  expect(errors).toEqual([]);
});
