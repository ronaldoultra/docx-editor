// Conditional content (`template-report-generation` task 3.4): `dx:if` and `dx:unless` at
// inline, block, and row level, with the scenarios of the requirement "Conditional content".

import { describe, expect, test } from 'bun:test';
import { fillTemplate } from '../template-fill.ts';
import { filled, partXml, rowTexts, textOf } from './template-fill-output.ts';
import { cell, p, run, sdt, tbl, templateDocxBytes, tr } from './template-docx.ts';

const fillText = async (body: string, data: unknown) =>
  textOf(partXml(filled(await fillTemplate(templateDocxBytes({ body }), data)).bytes));

const orderTable = (discountRow: string) =>
  tbl(
    tr(cell(run('Item')), cell(run('Price'))) +
      discountRow +
      tr(cell(run('Total')), cell(sdt('dx:field:order.total', run('total'))))
  );

describe('fillTemplate: conditional content', () => {
  test('discount row hidden', async () => {
    const body = orderTable(
      sdt('dx:if:order.hasDiscount', tr(cell(run('Discount')), cell(run('-10'))))
    );
    const result = filled(
      await fillTemplate(templateDocxBytes({ body }), {
        order: { hasDiscount: false, total: 90 },
      })
    );
    expect(rowTexts(partXml(result.bytes))).toEqual(['ItemPrice', 'Total90']);
  });

  test('discount row shown', async () => {
    const body = orderTable(
      sdt('dx:if:order.hasDiscount', tr(cell(run('Discount')), cell(run('-10'))))
    );
    const result = filled(
      await fillTemplate(templateDocxBytes({ body }), { order: { hasDiscount: true, total: 90 } })
    );
    expect(rowTexts(partXml(result.bytes))).toEqual(['ItemPrice', 'Discount-10', 'Total90']);
  });

  test('empty list message', async () => {
    const body = p(run('Products:')) + sdt('dx:unless:products', p(run('No products')));
    expect(await fillText(body, { products: [] })).toBe('Products:No products');
    expect(await fillText(body, { products: [{}] })).toBe('Products:');
  });

  test('a block-level dx:if', async () => {
    const body = p(run('A')) + sdt('dx:if:show', p(run('B'))) + p(run('C'));
    expect(await fillText(body, { show: 0 })).toBe('AC');
    expect(await fillText(body, { show: 1 })).toBe('ABC');
  });

  test('an inline dx:if', async () => {
    const body = p(run('Paid') + sdt('dx:if:order.late', run(' late')) + run('.'));
    expect(await fillText(body, { order: { late: false } })).toBe('Paid.');
    expect(await fillText(body, { order: { late: 'yes' } })).toBe('Paid late.');
    expect(await fillText(body, { order: {} })).toBe('Paid.');
  });

  test('a removed condition does not fill its fields or warn', async () => {
    const body = sdt('dx:if:customer', p(sdt('dx:field:customer.name', run('name'))));
    const result = filled(await fillTemplate(templateDocxBytes({ body }), {}));
    expect(result.warnings).toEqual([]);
  });

  test('a kept condition fills the fields it holds', async () => {
    const body = sdt('dx:if:customer', p(sdt('dx:field:customer.name', run('name'))));
    expect(await fillText(body, { customer: { name: 'Ana' } })).toBe('Ana');
  });

  test('a removed block that was the only block of a cell leaves an empty paragraph', async () => {
    const onlyBlockCell = `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${sdt(
      'dx:if:show',
      p(run('B'))
    )}</w:tc>`;
    const body = tbl(tr(cell(run('A')) + onlyBlockCell));
    const xml = partXml(filled(await fillTemplate(templateDocxBytes({ body }), {})).bytes);
    expect(rowTexts(xml)).toEqual(['A']);
    const cells = xml.split('<w:tc>').slice(1);
    for (const cellXml of cells) expect(cellXml).toMatch(/<w:p[ >/]/);
  });

  test('a table whose rows all went is removed', async () => {
    const body =
      p(run('Before')) +
      tbl(sdt('dx:if:show', tr(cell(run('A')), cell(run('B'))))) +
      p(run('After'));
    const xml = partXml(filled(await fillTemplate(templateDocxBytes({ body }), {})).bytes);
    expect(xml).not.toContain('<w:tbl>');
    expect(textOf(xml)).toBe('BeforeAfter');
  });
});
