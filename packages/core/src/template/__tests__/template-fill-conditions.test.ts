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

describe('fillTemplate: comparisons (report-template-comparisons)', () => {
  const negative = p(run('Value') + sdt('dx:if:valor<0', run(' (negative)')) + run('.'));

  test('negative value shown (spec scenario "Negative value shown")', async () => {
    expect(await fillText(negative, { valor: -12.5 })).toBe('Value (negative).');
    expect(await fillText(negative, { valor: 0 })).toBe('Value.');
  });

  test('missing value (spec scenario "Missing value")', async () => {
    const body = sdt('dx:unless:status="CANCELADA"', p(run('Valid')));
    const result = filled(await fillTemplate(templateDocxBytes({ body }), {}));
    expect(textOf(partXml(result.bytes))).toBe('Valid');
    expect(result.warnings).toEqual([]);
    expect(await fillText(body, { status: 'CANCELADA' })).toBe('');
    expect(await fillText(body, { status: 'ABERTA' })).toBe('Valid');
    expect(await fillText(body, { status: null })).toBe('Valid');
  });

  test('text against a number (spec scenario "Text against a number")', async () => {
    const result = filled(
      await fillTemplate(templateDocxBytes({ body: negative }), { valor: '-12,50' })
    );
    expect(textOf(partXml(result.bytes))).toBe('Value.');
    expect(result.warnings).toEqual([
      expect.objectContaining({ code: 'type-mismatch', path: 'valor' }),
    ]);
  });

  test('a type mismatch in strict mode rejects the fill', async () => {
    const result = await fillTemplate(
      templateDocxBytes({ body: negative }),
      { valor: '-12,50' },
      { strict: true }
    );
    expect(result).toMatchObject({ ok: false, code: 'type-mismatch', path: 'valor' });
  });

  test('a row band with a comparison in a list', async () => {
    const body = tbl(
      sdt(
        'dx:list:vendas',
        sdt('dx:unless:status="CANCELADA"', tr(cell(sdt('dx:field:id', run('id')))))
      )
    );
    const data = {
      vendas: [{ id: 'A', status: 'ABERTA' }, { id: 'B', status: 'CANCELADA' }, { id: 'C' }],
    };
    const xml = partXml(filled(await fillTemplate(templateDocxBytes({ body }), data)).bytes);
    expect(rowTexts(xml)).toEqual(['A', 'C']);
  });

  test('a boolean comparison and every number operator', async () => {
    const flag = sdt('dx:if:pago=false', p(run('Open')));
    expect(await fillText(flag, { pago: false })).toBe('Open');
    expect(await fillText(flag, { pago: true })).toBe('');
    const cases: ReadonlyArray<[string, number, string]> = [
      ['=10', 10, 'X'],
      ['!=10', 10, ''],
      ['<=10', 10, 'X'],
      ['>=10.5', 10, ''],
      ['>9.99', 10, 'X'],
    ];
    for (const [tail, total, expected] of cases) {
      expect(await fillText(sdt(`dx:if:total${tail}`, p(run('X'))), { total })).toBe(expected);
    }
  });

  test('a template with an invalid comparison does not fill', async () => {
    const body = sdt('dx:if:status="ABERTA', p(run('x')));
    const result = await fillTemplate(templateDocxBytes({ body }), { status: 'ABERTA' });
    expect(result).toMatchObject({ ok: false, code: 'invalid-template' });
  });
});
