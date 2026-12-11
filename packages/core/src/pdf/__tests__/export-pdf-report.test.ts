// The PDF of a filled report (`template-report-generation` task 5.2).
//
// The reference template filled with 6 dates of the fixture sales runs over several pages. The
// PDF has one page for each page of the engine layout, and it paints no content control and
// no `dx:` tag. A template font with no face gets a substitute and a warning that names it.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openDocumentForExport } from '../../export/export-session.ts';
import { createFixedMeasurer } from '../../layout/fixed-measurer.ts';
import { contentControlsOfLayout } from '../../layout/semantic-record-queries.ts';
import {
  attachRows,
  groupRows,
  type DataRecord,
  type DataResult,
} from '../../template/template-data.ts';
import { fillTemplate } from '../../template/template-fill.ts';
import { templateFonts } from '../../template/template-fonts.ts';
import { fieldParagraph, templateDocxBytes } from '../../template/__tests__/template-docx.ts';
import { filled } from '../../template/__tests__/template-fill-output.ts';
import { exportPdf } from '../export-pdf.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';

const FIXTURES = new URL('../../template/__tests__/fixtures/', import.meta.url);
const readFixture = (name: string) => readFileSync(new URL(name, FIXTURES));

function unwrap<T>(result: DataResult<T>): T {
  if (!result.ok) throw new Error(`refused: ${result.code} ${result.detail}`);
  return result.data;
}

/** The fixture sales and products, repeated on `days` dates, as the template lists them. */
function salesOnDays(days: number): DataRecord {
  const json = JSON.parse(readFixture('sales-by-date.json').toString('utf8')) as DataRecord;
  const vendas: DataRecord[] = [];
  const produtos: DataRecord[] = [];
  for (let day = 0; day < days; day += 1) {
    for (const sale of json.vendas as DataRecord[]) {
      const id = day * 1000 + (sale.VENDA_ID as number);
      vendas.push({
        ...sale,
        VENDA_ID: id,
        DTACOMP: `2026-11-${String(day + 1).padStart(2, '0')}`,
      });
      for (const product of json.produtos as DataRecord[])
        if (product.VENDA_ID === sale.VENDA_ID) produtos.push({ ...product, VENDA_ID: id });
    }
  }
  const sales = unwrap(attachRows(vendas, produtos, { on: 'VENDA_ID', as: 'produtos' }));
  const grouped = unwrap(
    // The template computes the day totals and the grand total with `dx:sum`.
    groupRows(sales, { groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas' })
  );
  return { ...json, ...grouped };
}

/** Every span text of a layout, page by page, joined with no separator. */
function layoutText(pages: readonly unknown[]): string {
  const texts: string[] = [];
  const walk = (value: unknown): void => {
    if (Array.isArray(value)) {
      for (const item of value) walk(item);
      return;
    }
    if (value === null || typeof value !== 'object') return;
    for (const [key, child] of Object.entries(value)) {
      if (key === 'text' && typeof child === 'string') texts.push(child);
      else walk(child);
    }
  };
  walk(pages);
  return texts.join('');
}

describe('exportPdf: a filled report', async () => {
  const { bytes } = filled(
    await fillTemplate(new Uint8Array(readFixture('template-sales-by-date.docx')), salesOnDays(6), {
      schema: JSON.parse(readFixture('sales-by-date.schema.json').toString('utf8')),
      issuedAt: '2026-12-04T13:22:00',
    })
  );

  test('each page shows its page number, the page count, and the issue time', async () => {
    // Spec scenario "Page X of Y in the footer" of `report-system-fields`.
    const opened = openDocumentForExport(bytes, { measurer: createFixedMeasurer() });
    if (!opened.ok) throw new Error(opened.reason);
    try {
      const layout = await opened.session.layout();
      const count = layout.pages.length;
      expect(count).toBeGreaterThan(2);
      layout.pages.forEach((page, index) => {
        const text = layoutText([page]);
        expect(text).toContain(`Página ${index + 1} de ${count}`);
        expect(text).toContain('Emitido em: 04/12/2026 13:22');
      });
    } finally {
      opened.session.dispose();
    }
  });

  test('the PDF has the same page count as the engine layout', async () => {
    const opened = openDocumentForExport(bytes, { measurer: createFixedMeasurer() });
    if (!opened.ok) throw new Error(opened.reason);
    try {
      const layout = await opened.session.layout();
      expect(layout.pages.length).toBeGreaterThan(1);
      const pdf = await exportPdf(bytes, { measurer: createFixedMeasurer() });
      expect(pdf.pageCount).toBe(layout.pages.length);
    } finally {
      opened.session.dispose();
    }
  });

  test('the laid-out report holds no content control and no marker text', async () => {
    const opened = openDocumentForExport(bytes, { measurer: createFixedMeasurer() });
    if (!opened.ok) throw new Error(opened.reason);
    try {
      const layout = await opened.session.layout();
      expect(contentControlsOfLayout(layout)).toHaveLength(0);
      const text = layoutText(layout.pages);
      expect(text).toContain('Mercearia Boa Vista');
      expect(text).not.toContain('dx:');
      expect(text).not.toContain('{{');
    } finally {
      opened.session.dispose();
    }
  });

  test('the packaged faces cover the template fonts with no font warning', async () => {
    const opened = readOoxmlPackage(bytes);
    if (!opened.ok) throw new Error(opened.reason);
    expect(templateFonts(opened.package)).toContain('Calibri');
    const pdf = await exportPdf(bytes);
    expect(pdf.pageCount).toBeGreaterThan(1);
    expect(new TextDecoder().decode(pdf.bytes.subarray(0, 5))).toBe('%PDF-');
    const codes = pdf.warnings.map((warning) => warning.code);
    expect(codes).not.toContain('font-substituted');
    expect(codes).not.toContain('font-not-resolved');
    expect(codes).not.toContain('standard-font-fallback');
  });
});

describe('exportPdf: a template font with no face', () => {
  test('a substitute draws the font, and the warning names it', async () => {
    const gotham = '<w:rPr><w:rFonts w:ascii="Gotham" w:hAnsi="Gotham"/></w:rPr>';
    const template = templateDocxBytes({
      body: fieldParagraph('company').replace('<w:r>', `<w:r>${gotham}`),
    });
    const { bytes } = filled(await fillTemplate(template, { company: 'Comercial Exemplo Ltda.' }));
    const pdf = await exportPdf(bytes);
    expect(pdf.pageCount).toBe(1);
    const warning = pdf.warnings.find((entry) => entry.code === 'font-substituted');
    expect(warning?.families).toEqual(['Gotham']);
    expect(warning?.count).toBe(1);
    expect(pdf.warnings.map((entry) => entry.code)).not.toContain('font-not-resolved');
  });
});
