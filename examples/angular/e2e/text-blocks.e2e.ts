// Browser tests for the text-blocks pane of <docx-editor> in the example app. The app is the
// external host: it owns the blocks and shows each `(textBlockInsert)` in its status line.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const TABLE = fileURLToPath(new URL('./fixtures/table-cell-selection-drag.docx', import.meta.url));
const CARD = 'docx-editor [data-docx-text-block-card][data-block-id="solicitante"]';
const LINES = ['Nome completo:', 'CPF:', 'Telefone:'];

async function open(page: Page, file: string) {
  await page.setInputFiles('input[type=file]', file);
  await page.locator('.docx-page').first().waitFor();
  await expect(page.getByTestId('status')).toContainText('última: load');
  // The pane starts closed. Open it with its toggle.
  await page.locator('docx-editor [data-docx-text-blocks-toggle]').click();
  await expect(page.locator('docx-editor docx-editor-text-blocks')).toHaveAttribute(
    'data-open',
    'true'
  );
}

/** Saves through the app's Salvar button and returns the saved `word/document.xml`. */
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

/** A point in the gray area to the left of the first page. */
async function besidePage(page: Page): Promise<{ x: number; y: number }> {
  const box = (await page.locator('.docx-page').first().boundingBox())!;
  return { x: box.x - 30, y: box.y + 120 };
}

/** Presses the mouse on a card and moves it past the CDK drag threshold. */
async function startDrag(page: Page, card: Locator) {
  const start = await centerOf(card);
  await page.mouse.move(start.x, start.y);
  await page.mouse.down();
  await page.mouse.move(start.x - 10, start.y + 10, { steps: 5 });
}

/** Moves the dragged card in several steps, so CDK reports each pointer move. */
async function dragTo(page: Page, point: { x: number; y: number }) {
  await page.mouse.move(point.x, point.y, { steps: 12 });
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

    test('in text box mode, a table refuses the card and a drop on a body paragraph inserts a text box', async ({
      page,
    }) => {
      await open(page, TABLE);
      const pane = page.locator('docx-editor docx-editor-text-blocks');
      const textOnly = pane.getByRole('radio', { name: 'Apenas texto' });
      const textBox = pane.getByRole('radio', { name: 'Caixa de texto' });
      await expect(textOnly).toHaveAttribute('aria-checked', 'true');
      await textBox.click();
      await expect(textBox).toHaveAttribute('aria-checked', 'true');
      await expect(textOnly).toHaveAttribute('aria-checked', 'false');

      const cell = page
        .locator('.docx-table-cell')
        .filter({ hasText: 'Quarterly planning notes' })
        .first();
      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      const overlayRect = page.locator('docx-editor [data-docx-text-block-invalid-rect]');
      const overlayStatus = page.locator('docx-editor [data-docx-text-block-drop-status]');

      await startDrag(page, page.locator(CARD));
      await dragTo(page, await centerOf(cell));
      await expect(overlayRect).toBeVisible();
      await expect(overlayStatus).toHaveText(
        'Não é possível inserir caixas de texto dentro de uma tabela'
      );
      const rect = (await overlayRect.boundingBox())!;
      const cellBox = (await cell.boundingBox())!;
      expect(rect.x).toBeLessThanOrEqual(cellBox.x + 1);
      expect(rect.x + rect.width).toBeGreaterThanOrEqual(cellBox.x + cellBox.width - 1);

      await dragTo(page, await centerOf(closing));
      await expect(overlayRect).toHaveCount(0);
      await expect(overlayStatus).toBeHidden();
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Dados do solicitante'
      );
      const xml = await savedDocumentXml(page);
      const boxes = xml.match(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g) ?? [];
      expect(boxes).toHaveLength(1);
      for (const line of LINES) expect(boxes[0]).toContain(line);
      // The text box is anchored to the paragraph after the table.
      const afterTable = xml.slice(xml.indexOf('</w:tbl>'));
      expect(afterTable).toContain('<w:txbxContent');
      expect(afterTable).toContain('Closing generated paragraph.');
      // A block without a style gives a transparent box without an outline.
      expect(xml).toMatch(/<\/a:prstGeom><a:noFill\/>/);
      expect(xml).toMatch(/<a:ln[^>]*><a:noFill\/>/);
      await expect(page.locator('docx-editor .docx-drawing-textbox-box')).toHaveCount(0);
    });

    test('in text box mode, a styled card paints its fill without an outline', async ({ page }) => {
      await open(page, TABLE);
      const pane = page.locator('docx-editor docx-editor-text-blocks');
      await pane.getByRole('radio', { name: 'Caixa de texto' }).click();
      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      const card = page.locator(
        'docx-editor [data-docx-text-block-card][data-block-id="observacao-caixa"]'
      );
      await card.scrollIntoViewIfNeeded();
      await startDrag(page, card);
      await dragTo(page, await centerOf(closing));
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Observação em destaque'
      );
      // The block sets only a fill: the box is gray and has no outline.
      const xml = await savedDocumentXml(page);
      expect(xml).toContain('<a:solidFill><a:srgbClr val="A1A1A1"/></a:solidFill>');
      expect(xml).toMatch(/<a:ln[^>]*><a:noFill\/>/);
      const painted = page.locator('docx-editor .docx-drawing-textbox-box').first();
      await expect(painted).toHaveCSS('background-color', 'rgb(161, 161, 161)');
      await expect(painted).toHaveCSS('border-top-style', 'none');
      // The box takes the size of its short text: far narrower than half the page width, and
      // shorter than the 90 pt default box.
      expect(xml).toContain('<a:spAutoFit/>');
      const [, cx, cy] = xml.match(/<wp:extent cx="(\d+)" cy="(\d+)"\/>/)!;
      expect(Number(cx)).toBeLessThan((306 / 2) * 12_700);
      expect(Number(cy)).toBeLessThan((90 / 2) * 12_700);
      const pageBox = (await page.locator('.docx-page').first().boundingBox())!;
      const boxSize = (await painted.boundingBox())!;
      expect(boxSize.width).toBeLessThan(pageBox.width / 4);
      expect(boxSize.height).toBeLessThan(pageBox.height / 16);
      expect(boxSize.width).toBeGreaterThan(0);
    });

    test('in text box mode, the pane style controls set the fill and the outline of the next box', async ({
      page,
    }) => {
      await open(page, TABLE);
      const pane = page.locator('docx-editor docx-editor-text-blocks');
      await expect(pane.getByLabel('Preenchimento', { exact: true })).toHaveCount(0);
      await pane.getByRole('radio', { name: 'Caixa de texto' }).click();
      await expect(pane.getByText('Estilo da caixa de texto')).toBeVisible();
      await pane.getByLabel('Preenchimento', { exact: true }).check();
      await pane.getByLabel('Cor do preenchimento').fill('#fce4d6');
      await pane.getByLabel('Contorno', { exact: true }).check();
      await pane.getByLabel('Cor do contorno').fill('#c00000');
      await pane.getByLabel('Espessura do contorno (pt)').fill('3');
      await pane.getByLabel('Espessura do contorno (pt)').press('Enter');

      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      await startDrag(page, page.locator(CARD));
      await dragTo(page, await centerOf(closing));
      await page.mouse.up();
      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Dados do solicitante'
      );
      const painted = page.locator('docx-editor .docx-drawing-textbox-box').first();
      await expect(painted).toHaveCSS('background-color', 'rgb(252, 228, 214)');
      await expect(painted).toHaveCSS('border-top-color', 'rgb(192, 0, 0)');
      const xml = await savedDocumentXml(page);
      expect(xml).toContain('<a:solidFill><a:srgbClr val="FCE4D6"/></a:solidFill>');
      expect(xml).toContain('<a:ln w="38100"><a:solidFill><a:srgbClr val="C00000"/>');
    });

    test('a card dragged off the page shows the invalid feedback, and a drop on a body paragraph inserts its text', async ({
      page,
    }) => {
      await open(page, TABLE);
      const pane = page.locator('docx-editor docx-editor-text-blocks');
      await expect(pane).toHaveAttribute('data-open', 'true');
      const card = page.locator(CARD);
      await expect(card).toContainText('Dados do solicitante');

      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      const overlayStatus = page.locator('docx-editor [data-docx-text-block-drop-status]');
      const preview = page.locator('[data-docx-text-block-preview]');

      await startDrag(page, card);
      await dragTo(page, await besidePage(page));
      await expect(overlayStatus).toBeVisible();
      await expect(overlayStatus).toHaveText('Solte o bloco sobre uma página');
      await expect(preview).toHaveAttribute('data-invalid', '');

      // A body paragraph on page 1 clears the invalid feedback.
      await dragTo(page, await centerOf(closing));
      await expect(overlayStatus).toBeHidden();
      await expect(preview).not.toHaveAttribute('data-invalid', '');
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Dados do solicitante'
      );
      await expect(overlayStatus).toBeHidden();

      const xml = await savedDocumentXml(page);
      expect(xml).not.toContain('<w:drawing');
      expect(xml).not.toContain('<w:txbxContent');
      // The text lands in the paragraph after the table, one paragraph for each line.
      const afterTable = xml.slice(xml.indexOf('</w:tbl>'));
      for (const line of LINES) expect(afterTable).toContain(line);
      expect(xml.slice(0, xml.indexOf('</w:tbl>'))).not.toContain(LINES[0]);
    });

    test('a formatted card dropped on a body paragraph keeps its bold, color, and italic runs', async ({
      page,
    }) => {
      await open(page, TABLE);
      const card = page.locator(
        'docx-editor [data-docx-text-block-card][data-block-id="aviso-formatado"]'
      );
      await card.scrollIntoViewIfNeeded();
      // The card shows the plain description, never the block html.
      await expect(card).toContainText('Negrito, itálico e cor');
      await expect(card.locator('b, i, span[style]')).toHaveCount(0);

      const closing = page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first();
      await startDrag(page, card);
      await dragTo(page, await centerOf(closing));
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Aviso importante'
      );
      const afterTable = (await savedDocumentXml(page)).split('</w:tbl>').at(-1)!;
      expect(afterTable).not.toContain('<w:txbxContent');
      expect(afterTable).toMatch(/<w:b\/>[\s\S]*?<w:t[^>]*>Atenção:<\/w:t>/);
      expect(afterTable).toMatch(/<w:color w:val="C00000"\/>[\s\S]*?<w:t[^>]*>todos<\/w:t>/);
      expect(afterTable).toMatch(/<w:i\/>[\s\S]*?<w:t[^>]*>Campos marcados/);
    });

    test('a card dropped on a table cell inserts its text in the cell', async ({ page }) => {
      await open(page, TABLE);
      const cell = page
        .locator('.docx-table-cell')
        .filter({ hasText: 'Quarterly planning notes' })
        .first();

      await startDrag(page, page.locator(CARD));
      await dragTo(page, await centerOf(cell));
      await expect(page.locator('docx-editor [data-docx-text-block-drop-status]')).toBeHidden();
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Dados do solicitante'
      );
      const xml = await savedDocumentXml(page);
      console.log('DEBUG', (xml.match(/<wps:spPr>[\s\S]*?<\/wps:spPr>/g) ?? []).join(' || '));
      console.log(
        'DEBUG',
        await page
          .locator('docx-editor .docx-page svg')
          .evaluateAll((n) => n.map((e) => e.outerHTML.slice(0, 400)).join(' || '))
      );
      const table = xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>'));
      for (const line of LINES) expect(table).toContain(line);
    });

    test('a card dropped off the page changes nothing and reports the refusal', async ({
      page,
    }) => {
      await open(page, TABLE);
      const before = await savedDocumentXml(page);

      await startDrag(page, page.locator(CARD));
      await dragTo(page, await besidePage(page));
      await expect(page.locator('docx-editor [data-docx-text-block-drop-status]')).toBeVisible();
      await page.mouse.up();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco recusado: Dados do solicitante (outsidePage)'
      );
      await expect(page.locator('docx-editor [data-docx-text-block-drop-status]')).toBeHidden();
      expect(await savedDocumentXml(page)).toBe(before);
    });

    test('the pane form creates a block that the host receives, and the card inserts it', async ({
      page,
    }) => {
      await open(page, TABLE);
      const pane = page.locator('docx-editor docx-editor-text-blocks');
      await pane.getByRole('textbox', { name: 'Nome do bloco' }).fill('Bloco do teste');
      await pane
        .getByRole('textbox', { name: 'Texto', exact: true })
        .fill('Texto criado no painel');
      await pane.getByRole('button', { name: 'Adicionar bloco' }).click();

      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco criado: Bloco do teste'
      );
      const card = pane.locator('[data-docx-text-block-card]', { hasText: 'Bloco do teste' });
      await expect(card).toContainText('Meus blocos');

      await page
        .locator('[data-paragraph-id][data-start]')
        .filter({ hasText: 'Closing' })
        .first()
        .click();
      await card.click();
      await expect(page.getByTestId('text-block-status')).toHaveText(
        'bloco inserido: Bloco do teste'
      );
      expect(await savedDocumentXml(page)).toContain('Texto criado no painel');
    });
  });
}

test('a card drag to the bottom edge of the pages scrolls them', async ({ page }) => {
  await page.goto('/');
  await open(page, fileURLToPath(new URL('./fixtures/styled-sample.docx', import.meta.url)));
  const scroller = page.locator('docx-editor docx-editor-viewport').first();
  expect(await scroller.evaluate((element) => element.scrollTop)).toBe(0);

  const card = (await page.locator(CARD).boundingBox())!;
  const pages = (await scroller.boundingBox())!;
  await page.mouse.move(card.x + 10, card.y + card.height / 2);
  await page.mouse.down();
  // Past the drag threshold, then near the bottom edge of the pages, and hold.
  await page.mouse.move(card.x + 30, card.y + card.height / 2 + 10, { steps: 5 });
  await page.mouse.move(pages.x + pages.width / 2, pages.y + pages.height - 4, { steps: 10 });
  await expect(page.locator('.cdk-drag-preview')).toHaveCount(1);
  await expect.poll(() => scroller.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
  await page.mouse.up();
});
