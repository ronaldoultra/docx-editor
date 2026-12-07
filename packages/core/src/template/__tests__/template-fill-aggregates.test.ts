// Aggregate fill (`report-designer-priorities` task 3.4): every scenario of
// `report-template-aggregates`, the limits, and the rounding that `groupRows` shares.

import { describe, expect, test } from 'bun:test';
import { groupRows } from '../template-data.ts';
import { fillTemplate, type FillTemplateOptions } from '../template-fill.ts';
import { filled, partXml, textOf } from './template-fill-output.ts';
import { p, run, sdt, templateDocxBytes } from './template-docx.ts';

const aggregate = (tag: string) => sdt(tag, run('0'), '<w:text/>');
/** One paragraph for each tag, with a `|` after each value, so empty values show. */
const body = (...tags: string[]) => tags.map((tag) => p(aggregate(tag) + run('|'))).join('');

const fill = (template: string, data: unknown, options: FillTemplateOptions = {}) =>
  fillTemplate(templateDocxBytes({ body: template }), data, options);
const fillText = async (template: string, data: unknown, options: FillTemplateOptions = {}) =>
  textOf(partXml(filled(await fill(template, data, options)).bytes));

const schemaOf = (fields: Record<string, unknown>) => ({ version: 1, fields });

const sales = (...totals: unknown[]) => totals.map((TOTAL) => ({ TOTAL }));
const brl = (value: number) =>
  new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(value);

describe('fillTemplate: aggregate paths resolve through lists', () => {
  test('total of one group (spec scenario "Total of one group")', async () => {
    const template = sdt('dx:list:dias', body('dx:sum:vendas.TOTAL'));
    const data = { dias: [{ vendas: sales(10, 20, 5.5) }, { vendas: sales(1) }] };
    expect(await fillText(template, data)).toBe('35.5|1|');
    const schema = schemaOf({ 'dias[].vendas[].TOTAL': { type: 'number', decimals: 2 } });
    expect(await fillText(template, data, { schema })).toBe('35,50|1,00|');
  });

  test('grand total over nested lists (spec scenario "Grand total over nested lists")', async () => {
    const data = {
      dias: [{ vendas: sales(10, 20) }, { vendas: [] }, { vendas: sales(5.5, 0.25) }],
    };
    expect(await fillText(body('dx:sum:dias.vendas.TOTAL'), data)).toBe('35.75|');
  });

  test('a $. path in a list reads from the root', async () => {
    const template = sdt('dx:list:dias', body('dx:sum:$.dias.vendas.TOTAL'));
    const data = { dias: [{ vendas: sales(1, 2) }, { vendas: sales(3) }] };
    expect(await fillText(template, data)).toBe('6|6|');
  });

  test('the fill order of lists and aggregates does not matter', async () => {
    const template =
      body('dx:sum:vendas.TOTAL') +
      sdt('dx:list:vendas', p(sdt('dx:field:TOTAL', run('x')))) +
      body('dx:sum:vendas.TOTAL');
    expect(await fillText(template, { vendas: sales(1, 2) })).toBe('3|123|');
  });
});

describe('fillTemplate: count', () => {
  test('count of a list (spec scenario "Count of a list")', async () => {
    expect(await fillText(body('dx:count:vendas'), { vendas: sales(1, 2, 3, 4) })).toBe('4|');
  });

  test('empty list (spec scenario "Empty list")', async () => {
    expect(await fillText(body('dx:count:vendas'), { vendas: [] })).toBe('0|');
  });

  test('a missing list counts 0', async () => {
    expect(await fillText(body('dx:count:vendas'), {})).toBe('0|');
  });

  test('every item of a list counts, a null item too', async () => {
    expect(await fillText(body('dx:count:vendas'), { vendas: [{}, null, 3] })).toBe('3|');
  });

  test('a value below a list counts when it is not null', async () => {
    const data = { vendas: [{ TOTAL: 1 }, { TOTAL: null }, {}, { TOTAL: 'x' }, { TOTAL: 0 }] };
    expect(await fillText(body('dx:count:vendas.TOTAL'), data)).toBe('3|');
  });

  test('a count is a whole number in the locale, whatever the schema', async () => {
    const vendas = Array.from({ length: 1234 }, () => ({}));
    const schema = schemaOf({ 'vendas[].TOTAL': { type: 'currency', currency: 'BRL' } });
    expect(await fillText(body('dx:count:vendas'), { vendas }, { schema })).toBe('1.234|');
  });
});

describe('fillTemplate: numeric aggregates', () => {
  test('text value in a sum (spec scenario "Text value in a sum")', async () => {
    const result = filled(
      await fill(body('dx:sum:vendas.TOTAL'), { vendas: sales(10, '96,54', 5) })
    );
    expect(textOf(partXml(result.bytes))).toBe('15|');
    expect(result.warnings).toEqual([
      expect.objectContaining({ code: 'type-mismatch', path: 'vendas.TOTAL' }),
    ]);
  });

  test('a skipped value in strict mode rejects the fill', async () => {
    const result = await fill(
      body('dx:sum:vendas.TOTAL'),
      { vendas: sales(10, '96,54') },
      { strict: true }
    );
    expect(result).toMatchObject({ ok: false, code: 'type-mismatch', path: 'vendas.TOTAL' });
  });

  test('a missing or null value is skipped with no warning', async () => {
    const result = filled(
      await fill(body('dx:sum:vendas.TOTAL'), { vendas: [{ TOTAL: 2 }, {}, { TOTAL: null }] })
    );
    expect(textOf(partXml(result.bytes))).toBe('2|');
    expect(result.warnings).toEqual([]);
  });

  test('average rounds (spec scenario "Average rounds")', async () => {
    const schema = schemaOf({ 'vendas[].TOTAL': { type: 'number', decimals: 2 } });
    const data = { vendas: sales(10, 10, 11) };
    expect(await fillText(body('dx:avg:vendas.TOTAL'), data)).toBe('10.33|');
    expect(await fillText(body('dx:avg:vendas.TOTAL'), data, { schema })).toBe('10,33|');
  });

  test('the declared decimals set the rounding', async () => {
    const schema = schemaOf({ 'vendas[].TOTAL': { type: 'number', decimals: 0 } });
    const data = { vendas: sales(10, 10, 11) };
    expect(await fillText(body('dx:avg:vendas.TOTAL'), data, { schema })).toBe('10|');
  });

  test('min and max', async () => {
    const data = { vendas: sales(3, -2.5, 7, 'x') };
    expect(await fillText(body('dx:min:vendas.TOTAL', 'dx:max:vendas.TOTAL'), data)).toBe(
      '-2.5|7|'
    );
  });

  test('a sum rounds as the groupRows totals do', async () => {
    const rows = [
      { day: 1, TOTAL: 0.1 },
      { day: 1, TOTAL: 0.2 },
      { day: 2, TOTAL: 1.005 },
      { day: 2, TOTAL: 2.675 },
    ];
    const grouped = groupRows(rows, {
      groups: [{ by: 'day', as: 'dias' }],
      items: 'vendas',
      sum: ['TOTAL'],
    });
    if (!grouped.ok) throw new Error(grouped.detail);
    const data = grouped.data as {
      dias: { totals: { TOTAL: number } }[];
      totals: { TOTAL: number };
    };
    const template =
      sdt('dx:list:dias', body('dx:sum:vendas.TOTAL')) + body('dx:sum:dias.vendas.TOTAL');
    const expected = [...data.dias.map((dia) => dia.totals.TOTAL), data.totals.TOTAL];
    expect(await fillText(template, data)).toBe(expected.map((value) => `${value}|`).join(''));
  });
});

describe('fillTemplate: aggregates over no numbers', () => {
  test('a sum of no numbers is 0', async () => {
    expect(await fillText(body('dx:sum:vendas.TOTAL'), { vendas: [] })).toBe('0|');
  });

  test('minimum of an empty list (spec scenario "Minimum of an empty list")', async () => {
    const result = filled(await fill(body('dx:min:vendas.TOTAL'), { vendas: [] }));
    expect(textOf(partXml(result.bytes))).toBe('|');
    expect(result.warnings).toEqual([
      expect.objectContaining({ code: 'missing-value', path: 'vendas.TOTAL' }),
    ]);
  });

  test('avg and max of no numbers are empty, and strict mode rejects', async () => {
    const result = filled(
      await fill(body('dx:avg:vendas.TOTAL', 'dx:max:vendas.TOTAL'), { vendas: sales('a') })
    );
    expect(textOf(partXml(result.bytes))).toBe('||');
    expect(result.warnings.map((warning) => warning.code)).toEqual([
      'type-mismatch',
      'missing-value',
      'type-mismatch',
      'missing-value',
    ]);
    expect(await fill(body('dx:avg:vendas.TOTAL'), { vendas: [] }, { strict: true })).toMatchObject(
      { ok: false, code: 'missing-value', path: 'vendas.TOTAL' }
    );
  });
});

describe('fillTemplate: aggregate format', () => {
  test('currency total (spec scenario "Currency total")', async () => {
    const schema = schemaOf({ 'vendas[].TOTAL': { type: 'currency', currency: 'BRL' } });
    const text = await fillText(
      body('dx:sum:vendas.TOTAL'),
      { vendas: sales(1000, 234.5) },
      {
        schema,
        locale: 'pt-BR',
      }
    );
    expect(text).toBe(`${brl(1234.5)}|`);
    expect(text).toContain('1.234,50');
  });

  test('the format of a nested key comes from the schema catalog', async () => {
    const schema = schemaOf({ 'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' } });
    const data = { dias: [{ vendas: sales(1, 2) }] };
    expect(await fillText(body('dx:sum:dias.vendas.TOTAL'), data, { schema })).toBe(`${brl(3)}|`);
  });
});

describe('fillTemplate: aggregate limits (spec requirement "Aggregate limits")', () => {
  test('too many values (spec scenario "Too many values")', async () => {
    const data = { dias: [{ vendas: sales(1, 2, 3) }, { vendas: sales(4, 5, 6) }] };
    const template = body('dx:sum:dias.vendas.TOTAL');
    expect(await fillText(template, data, { limits: { maxBlocks: 100 } })).toBe('21|');
    // The story counts a few blocks, so a low cap passes only through the values the sum reads.
    const result = await fill(template, data, { limits: { maxBlocks: 7 } });
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'dias.vendas.TOTAL' });
    expect('bytes' in result).toBe(false);
  });

  test('a list over maxListElements rejects', async () => {
    const result = await fill(
      body('dx:count:vendas'),
      { vendas: sales(1, 2, 3) },
      { limits: { maxListElements: 2 } }
    );
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', detail: 'list-over-2' });
  });

  test('an inherited key is never read', async () => {
    const vendas = sales(1, 2);
    const polluted = Object.create({ vendas }) as object;
    expect(await fillText(body('dx:count:vendas'), polluted)).toBe('0|');
  });
});
