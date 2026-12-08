// Browser test for the design grid of the report designer (`report-designer-snap-grid` task
// 3.2): the grid is off by default, Format > Grid shows and hides it, the preview shows none, and a
// floating box moved near a column start lines up with a painted line at zoom 100% and 150%.
import { expect, test, type Locator, type Page } from '@playwright/test';

const designer = (page: Page) => page.getByTestId('docx-report-designer');
const firstPage = (page: Page) => designer(page).locator('.docx-page').first();
const BOX = '.docx-drawing-textbox';
const FRAME = '.docx-image-selection-overlay__frame';
const GRID_GUIDE = '.docx-snap-guides__line[data-axis="x"][data-kind="grid"]';

// At 150% the page is wider than the pages area of a 1280 px window. A wide window keeps the
// moved box and the column lines on the screen.
test.use({ viewport: { width: 1920, height: 1080 } });

/** Choose Format > Grid of the design editor. The menu closes after the choice. */
async function chooseGrid(page: Page, checked: boolean) {
  await designer(page).getByRole('menuitem', { name: 'Formatar', exact: true }).click();
  const row = page.getByTestId('docx-report-designer-grid');
  await expect(row).toHaveAttribute('aria-checked', String(!checked));
  await row.click();
  await expect(row).toHaveCount(0);
}

/** The screen x of the painted column lines of the first page, by edge. */
async function gridLines(page: Page, edge: 'start' | 'end'): Promise<number[]> {
  return firstPage(page)
    .locator(`.docx-column-grid-column[data-grid-edge="${edge}"]`)
    .evaluateAll((lines) => lines.map((line) => line.getBoundingClientRect().x));
}

/** The left edge, the center, and the right edge of the box, in screen pixels. */
async function boxEdges(box: Locator): Promise<number[]> {
  return box.evaluate((element) => {
    const rect = element.getBoundingClientRect();
    return [rect.left, rect.left + rect.width / 2, rect.right];
  });
}

/** The distance from the nearest of `points` to the nearest of `lines`. */
function gap(points: readonly number[], lines: readonly number[]): number {
  return Math.min(...points.flatMap((point) => lines.map((line) => Math.abs(point - line))));
}

/**
 * Pick the zoom level from the zoom list of the toolbar. In a narrow window the zoom is in the
 * "Mais" panel.
 */
async function setZoom(page: Page, label: string) {
  const more = designer(page).getByRole('button', { name: 'Mais' });
  const inPanel = (await more.count()) > 0;
  if (inPanel) await more.click();
  const level = page.getByRole('button', { name: /^Nível de zoom:/ });
  await level.click();
  await page.getByRole('option', { name: label, exact: true }).click();
  await expect(level).toHaveAccessibleName(`Nível de zoom: ${label}`);
  if (inPanel) await more.click();
}

/**
 * Move the box with its frame until its left edge is 3 px to the right of a column start. The
 * box stays in the margin box. While the pointer holds the box, a grid guide shows on a painted
 * line. Then release. Returns the painted column lines.
 */
async function moveNearColumnStart(page: Page, box: Locator): Promise<number[]> {
  // Center the box, so the toolbar does not cover the top border of its frame.
  await box.evaluate((element) => element.scrollIntoView({ block: 'center', inline: 'center' }));
  await box.locator('.docx-drawing-textbox-content').click();
  const frame = designer(page).locator(FRAME);
  await expect(frame).toBeVisible();
  const starts = await gridLines(page, 'start');
  const ends = await gridLines(page, 'end');
  const lines = [...starts, ...ends];
  const [left, , right] = await boxEdges(box);
  // The first start is also the left margin, where a page guide shows, so it is not a target.
  const target = starts
    .slice(1)
    .find(
      (start) => Math.abs(start - left!) > 20 && start + 3 + right! - left! < Math.max(...ends)
    );
  expect(target).toBeDefined();

  const handle = (await frame.boundingBox())!;
  const at = { x: handle.x + handle.width / 4, y: handle.y + 1 };
  await page.mouse.move(at.x, at.y);
  await page.mouse.down();
  await page.mouse.move(at.x + target! + 3 - left!, at.y, { steps: 12 });
  const guides = designer(page).locator(GRID_GUIDE);
  await expect(guides).toHaveCount(1);
  const guide = await guides.evaluate((element) => {
    const rect = element.getBoundingClientRect();
    return rect.left + rect.width / 2;
  });
  expect(gap([guide], lines)).toBeLessThan(1);
  await page.mouse.up();
  await expect(guides).toHaveCount(0);
  return lines;
}

test('the design grid shows, hides, and aligns a moved box (report-designer-snap-grid task 3.2)', async ({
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

  // The grid is off by default. Format > Grid shows the default grid: 12 columns, so 24 column
  // lines, and the row lines.
  const grid = firstPage(page).locator('.docx-column-grid');
  await expect(grid).toHaveCount(0);
  await chooseGrid(page, true);
  await expect(grid).toHaveCount(1);
  await expect(grid).toHaveAttribute('aria-hidden', 'true');
  await expect(grid.locator('.docx-column-grid-column')).toHaveCount(24);
  await expect(grid.locator('.docx-column-grid-rows')).toHaveCount(1);

  // Format > Grid hides the grid and shows it again.
  await chooseGrid(page, false);
  await expect(designer(page).locator('.docx-column-grid')).toHaveCount(0);
  await chooseGrid(page, true);
  await expect(grid).toHaveCount(1);

  // The preview shows no grid. Design view shows it again.
  await page.getByTestId('docx-report-designer-preview-switch').click();
  const preview = page.getByTestId('docx-report-designer-preview');
  await expect(preview.locator('.docx-page').first()).toContainText('Comercial Exemplo Ltda.', {
    timeout: 30_000,
  });
  await expect(preview.locator('.docx-column-grid')).toHaveCount(0);
  await page.getByTestId('docx-report-designer-design').click();
  await expect(preview).toHaveCount(0);
  await expect(grid).toHaveCount(1);

  // A text box in a blank template. The menu inserts it at a body paragraph outside a table.
  await page.getByTestId('designer-new').click();
  await expect(structure.locator('[role="treeitem"]')).toHaveCount(0);
  const sheet = (await firstPage(page).boundingBox())!;
  await page.mouse.click(sheet.x + sheet.width / 2, sheet.y + 120);
  await designer(page).getByRole('menuitem', { name: 'Inserir', exact: true }).click();
  await page.getByRole('menuitem', { name: /^Caixa de texto/ }).click();
  const box = designer(page).locator(BOX);
  await expect(box).toHaveCount(1);

  for (const zoom of ['100%', '150%']) {
    await setZoom(page, zoom);
    const lines = await moveNearColumnStart(page, box);
    // An edge or the center of the released box is on a painted line, within a pixel.
    await expect
      .poll(async () => gap(await boxEdges(box), lines), { message: `zoom ${zoom}` })
      .toBeLessThan(1);
  }

  expect(errors).toEqual([]);
});
