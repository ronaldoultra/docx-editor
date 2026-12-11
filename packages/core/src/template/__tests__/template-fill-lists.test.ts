// List fill (`template-report-generation` task 3.5): the scenarios of the requirements "Lists
// repeat their prototype" and "Nested lists", with row bands, both list forms, and the limit.

import { describe, expect, test } from 'bun:test';
import { fillTemplate } from '../template-fill.ts';
import { filled, partXml, rowTexts, textOf } from './template-fill-output.ts';
import { cell, p, run, sdt, tbl, templateDocxBytes, tr } from './template-docx.ts';

const fillXml = async (body: string, data: unknown, options = {}) =>
  partXml(filled(await fillTemplate(templateDocxBytes({ body }), data, options)).bytes);

const field = (path: string) => sdt(`dx:field:${path}`, run(path));

const productTable = tbl(
  tr(cell(run('Product')), cell(run('Price'))) +
    sdt('dx:list:products', tr(cell(field('name')), cell(run('{{ price }}')))) +
    tr(cell(run('Total')), cell(field('total')))
);

const products = [
  { name: 'Pen', price: 2 },
  { name: 'Ink', price: 7 },
  { name: 'Pad', price: 3 },
];

describe('fillTemplate: lists repeat their prototype', () => {
  test('product rows in a table', async () => {
    const xml = await fillXml(productTable, { products, total: 12 });
    expect(rowTexts(xml)).toEqual(['ProductPrice', 'Pen2', 'Ink7', 'Pad3', 'Total12']);
  });

  test('empty list', async () => {
    const xml = await fillXml(productTable, { products: [], total: 0 });
    expect(rowTexts(xml)).toEqual(['ProductPrice', 'Total0']);
  });

  test('a missing list is empty', async () => {
    const result = filled(
      await fillTemplate(templateDocxBytes({ body: productTable }), { total: 0 })
    );
    expect(rowTexts(partXml(result.bytes))).toEqual(['ProductPrice', 'Total0']);
    expect(result.warnings).toEqual([]);
  });

  test('a value that is not an array warns and empties the list', async () => {
    const result = filled(
      await fillTemplate(templateDocxBytes({ body: productTable }), { products: {}, total: 0 })
    );
    expect(rowTexts(partXml(result.bytes))).toEqual(['ProductPrice', 'Total0']);
    expect(result.warnings).toMatchObject([{ code: 'type-mismatch', path: 'products' }]);
  });

  test('a block-level list with a root path inside', async () => {
    const body = sdt('dx:list:items', p(field('name') + run(' of ') + field('$.owner')));
    const xml = await fillXml(body, { owner: 'Ana', items: [{ name: 'A' }, { name: 'B' }] });
    expect(textOf(xml)).toBe('A of AnaB of Ana');
  });

  test('a w15:repeatingSection list', async () => {
    const item = sdt('', p(field('name')), '<w15:repeatingSectionItem/>');
    const body = sdt('dx:list:items', item, '<w15:repeatingSection/>');
    const data = { items: [{ name: 'A' }, { name: 'B' }, { name: 'C' }] };
    const kept = await fillXml(body, data, { markers: 'keep' });
    expect(textOf(kept)).toBe('ABC');
    expect(kept.split('<w15:repeatingSectionItem/>').length - 1).toBe(3);
    // By default no repeating section stays in the output.
    const removed = await fillXml(body, data);
    expect(textOf(removed)).toBe('ABC');
    expect(removed).not.toContain('w15:repeatingSection');
  });

  test('a band of three rows', async () => {
    const band = sdt(
      'dx:list:orders',
      tr(cell(field('id')), cell(run(''))) +
        tr(cell(run('by')), cell(field('customer'))) +
        tr(cell(run('-')), cell(run('-')))
    );
    const xml = await fillXml(tbl(band), {
      orders: [
        { id: '1', customer: 'Ana' },
        { id: '2', customer: 'Bia' },
      ],
    });
    expect(rowTexts(xml)).toEqual(['1', 'byAna', '--', '2', 'byBia', '--']);
  });

  test('a list over the element limit', async () => {
    const result = await fillTemplate(templateDocxBytes({ body: productTable }), {
      products: Array.from({ length: 10_001 }, () => ({})),
    });
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'products' });
  });
});

describe('fillTemplate: nested lists', () => {
  test('sales grouped by date in one table', async () => {
    const band = sdt(
      'dx:list:dias',
      tr(cell(field('DTACOMP')), cell(run(''))) +
        sdt('dx:list:vendas', tr(cell(field('CLIENTE')), cell(field('TOTAL')))) +
        tr(cell(run('{{ totals.count }} sales')), cell(run('{{ totals.TOTAL }}')))
    );
    const body = tbl(tr(cell(run('Customer')), cell(run('Total'))) + band);
    const sale = (index: number) => ({ CLIENTE: `C${index}`, TOTAL: index });
    const xml = await fillXml(body, {
      dias: [
        {
          DTACOMP: 'd1',
          vendas: [1, 2, 3, 4].map(sale),
          totals: { count: 4, TOTAL: 10 },
        },
        {
          DTACOMP: 'd2',
          vendas: [5, 6, 7, 8, 9].map(sale),
          totals: { count: 5, TOTAL: 35 },
        },
      ],
    });
    expect(rowTexts(xml)).toEqual([
      'CustomerTotal',
      'd1',
      'C11',
      'C22',
      'C33',
      'C44',
      '4 sales10',
      'd2',
      'C55',
      'C66',
      'C77',
      'C88',
      'C99',
      '5 sales35',
    ]);
  });

  test('product subreport under each sale', async () => {
    const band = sdt(
      'dx:list:vendas',
      tr(cell(field('CLIENTE')), cell(run(''))) +
        sdt('dx:list:produtos', tr(cell(run('')), cell(field('NOME'))))
    );
    const xml = await fillXml(tbl(band), {
      vendas: [
        { CLIENTE: 'Ana', produtos: [{ NOME: 'Pen' }, { NOME: 'Ink' }] },
        { CLIENTE: 'Bia', produtos: [] },
      ],
    });
    expect(rowTexts(xml)).toEqual(['Ana', 'Pen', 'Ink', 'Bia']);
  });

  test('categories with products', async () => {
    const body = sdt(
      'dx:list:categories',
      p(field('name')) + sdt('dx:list:products', p(run('- ') + field('name')))
    );
    const xml = await fillXml(body, {
      categories: [
        { name: 'Pens', products: [{ name: 'Blue' }, { name: 'Red' }] },
        { name: 'Pads', products: [{ name: 'A4' }, { name: 'A5' }, { name: 'A6' }] },
      ],
    });
    expect(textOf(xml)).toBe('Pens- Blue- RedPads- A4- A5- A6');
  });

  test('four levels', async () => {
    const body = sdt(
      'dx:list:a',
      sdt('dx:list:b', sdt('dx:list:c', sdt('dx:list:d', p(field('v')))))
    );
    const leaf = (v: string) => ({ d: [{ v }, { v: v.toUpperCase() }] });
    const xml = await fillXml(body, {
      a: [{ b: [{ c: [leaf('x'), leaf('y')] }] }, { b: [{ c: [leaf('z')] }] }],
    });
    expect(textOf(xml)).toBe('xXyYzZ');
  });

  test('copies have unique control and paragraph ids', async () => {
    const xml = await fillXml(productTable, { products, total: 12 });
    const ids = (attribute: string) => {
      const found: string[] = [];
      let index = xml.indexOf(attribute);
      while (index >= 0) {
        const start = index + attribute.length;
        found.push(xml.slice(start, xml.indexOf('"', start)));
        index = xml.indexOf(attribute, start);
      }
      return found;
    };
    for (const attribute of ['<w:id w:val="', 'w14:paraId="']) {
      const found = ids(attribute);
      expect(new Set(found).size).toBe(found.length);
    }
  });
});
