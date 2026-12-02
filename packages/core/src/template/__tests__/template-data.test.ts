// `groupRows` and `attachRows` (`template-report-generation` task 2.8): one test per scenario
// of "Group flat rows", "Group sums", "Attach detail rows", and "Data helper limits", and the
// preparation of `sales-by-date.json` into the nested data of the fixture.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  attachRows,
  groupRows,
  MAX_DATA_ROWS,
  type DataRecord,
  type DataResult,
} from '../template-data.ts';
import { readTemplateSchema } from '../template-schema.ts';

const FIXTURES = new URL('./fixtures/', import.meta.url);

function unwrap<T>(result: DataResult<T>) {
  if (!result.ok) throw new Error(`refused: ${result.code} ${result.detail}`);
  return result;
}

const list = (record: unknown, name: string) => (record as DataRecord)[name] as DataRecord[];
const totals = (record: unknown) => (record as DataRecord).totals as DataRecord;

/** 9 sale rows sorted by date: 4 on 2026-11-06 and 5 on 2026-11-09. */
function nineSales(): DataRecord[] {
  const first = [17.32, 96.54, 96.54, 96.54];
  const second = [150, 42.35, 213.8, 9.9, 388.47];
  return [
    ...first.map((total, index) => ({
      VENDA_ID: 101 + index,
      DTACOMP: '2026-11-06',
      QTD: 1,
      TOTAL: total,
    })),
    ...second.map((total, index) => ({
      VENDA_ID: 105 + index,
      DTACOMP: '2026-11-09',
      QTD: 2,
      TOTAL: total,
    })),
  ];
}

const BY_DATE = {
  groups: [{ by: 'DTACOMP', as: 'dias' }],
  items: 'vendas',
  sum: ['QTD', 'TOTAL'],
} as const;

describe('groupRows: "Group flat rows"', () => {
  test('sales by date (spec scenario)', () => {
    const rows = nineSales();
    const before = structuredClone(rows);
    const { data, warnings } = unwrap(groupRows(rows, BY_DATE));
    expect(warnings).toEqual([]);
    const dias = list(data, 'dias');
    expect(dias.map((day) => list(day, 'vendas').length)).toEqual([4, 5]);
    expect(dias.map((day) => day.key)).toEqual(['2026-11-06', '2026-11-09']);
    expect(dias.map((day) => ({ ...totals(day) }))).toEqual([
      { count: 4, QTD: 4, TOTAL: 306.94 },
      { count: 5, QTD: 10, TOTAL: 804.52 },
    ]);
    expect({ ...totals(data) }).toEqual({ count: 9, QTD: 14, TOTAL: 1111.46 });
    // A group holds the fields of its first row.
    expect(dias[1]!.VENDA_ID).toBe(105);
    // The input is unchanged.
    expect(rows).toEqual(before);
  });

  test('unsorted rows (spec scenario)', () => {
    const rows = ['2026-11-06', '2026-11-09', '2026-11-06'].map((DTACOMP) => ({ DTACOMP }));
    const { data } = unwrap(groupRows(rows, { ...BY_DATE, sum: [] }));
    expect(list(data, 'dias').map((day) => day.key)).toEqual([
      '2026-11-06',
      '2026-11-09',
      '2026-11-06',
    ]);
  });

  test('two levels: a key change at the outer level restarts the inner level', () => {
    const rows = [
      { region: 'N', city: 'A', v: 1 },
      { region: 'N', city: 'A', v: 2 },
      { region: 'N', city: 'B', v: 3 },
      { region: 'S', city: 'B', v: 4 },
    ];
    const { data } = unwrap(
      groupRows(rows, {
        groups: [
          { by: 'region', as: 'regions' },
          { by: 'city', as: 'cities' },
        ],
        items: 'rows',
        sum: ['v'],
      })
    );
    const regions = list(data, 'regions');
    expect(regions.map((region) => list(region, 'cities').map((city) => city.key))).toEqual([
      ['A', 'B'],
      ['B'],
    ]);
    expect(regions.map((region) => totals(region).v)).toEqual([6, 4]);
    expect(list(list(regions[0], 'cities')[0], 'rows')).toHaveLength(2);
  });

  test('a custom count name and decimal places', () => {
    const rows = [
      { g: 1, x: 1.23456 },
      { g: 1, x: 1 },
    ];
    const { data } = unwrap(
      groupRows(rows, {
        groups: [{ by: 'g', as: 'gs' }],
        items: 'rows',
        sum: ['x'],
        count: 'n',
        decimals: 3,
      })
    );
    expect({ ...totals(data) }).toEqual({ n: 2, x: 2.235 });
  });

  test('output objects are new and have no prototype', () => {
    const rows = nineSales();
    const { data } = unwrap(groupRows(rows, BY_DATE));
    const day = list(data, 'dias')[0]!;
    const sale = list(day, 'vendas')[0]!;
    for (const record of [data, day, sale, totals(day)]) {
      expect(Object.getPrototypeOf(record)).toBeNull();
    }
    expect(sale).not.toBe(rows[0]);
    expect('toString' in sale).toBe(false);
  });
});

describe('groupRows: "Group sums"', () => {
  test('decimal sums (spec scenario)', () => {
    const rows = [17.32, 96.54, 96.54, 96.54].map((TOTAL) => ({ DTACOMP: 'd', TOTAL }));
    const { data } = unwrap(groupRows(rows, { ...BY_DATE, sum: ['TOTAL'] }));
    expect(totals(list(data, 'dias')[0]).TOTAL).toBe(306.94);
  });

  test('0.1 + 0.2 is 0.3', () => {
    const rows = [0.1, 0.2].map((TOTAL) => ({ DTACOMP: 'd', TOTAL }));
    expect(totals(unwrap(groupRows(rows, { ...BY_DATE, sum: ['TOTAL'] })).data).TOTAL).toBe(0.3);
  });

  test('text in a sum field (spec scenario)', () => {
    const rows = [
      { DTACOMP: 'd', TOTAL: 10 },
      { DTACOMP: 'd', TOTAL: '96,54' },
      { DTACOMP: 'd', TOTAL: Number.NaN },
      { DTACOMP: 'd' },
    ];
    const { data, warnings } = unwrap(groupRows(rows, { ...BY_DATE, sum: ['TOTAL'] }));
    expect(totals(data).TOTAL).toBe(10);
    expect(warnings).toEqual([{ code: 'type-mismatch', field: 'TOTAL', rows: 3, firstRow: 1 }]);
  });
});

describe('attachRows: "Attach detail rows"', () => {
  test('products under sales (spec scenario)', () => {
    const sales = [{ VENDA_ID: 1 }, { VENDA_ID: 2 }];
    const products = [
      { VENDA_ID: 1, P: 'a' },
      { VENDA_ID: 2, P: 'b' },
      { VENDA_ID: 1, P: 'c' },
    ];
    const before = structuredClone([sales, products]);
    const { data } = unwrap(attachRows(sales, products, { on: 'VENDA_ID', as: 'produtos' }));
    expect(data.map((sale) => list(sale, 'produtos').map((product) => product.P))).toEqual([
      ['a', 'c'],
      ['b'],
    ]);
    expect([sales, products]).toEqual(before);
    expect(data[0]).not.toBe(sales[0]);
    expect(Object.getPrototypeOf(data[0])).toBeNull();
  });

  test('a parent with no child row gets an empty list', () => {
    const { data } = unwrap(
      attachRows([{ id: 1 }, { id: 2 }], [{ id: 1 }], { on: 'id', as: 'items' })
    );
    expect(data.map((parent) => list(parent, 'items').length)).toEqual([1, 0]);
  });

  test('link values compare strictly, and a child without one belongs to no parent', () => {
    const { data } = unwrap(
      attachRows([{ id: 1 }, { id: '1' }, {}], [{ id: 1 }, { id: '1' }, { x: 0 }], {
        on: 'id',
        as: 'items',
      })
    );
    expect(data.map((parent) => list(parent, 'items').length)).toEqual([1, 1, 0]);
  });
});

describe('"Data helper limits"', () => {
  test('forbidden list name (spec scenario)', () => {
    const result = groupRows(nineSales(), {
      groups: [{ by: 'DTACOMP', as: '__proto__' }],
      items: 'vendas',
    });
    expect(result).toMatchObject({ ok: false, code: 'invalid-path' });
  });

  test.each([
    [{ groups: [{ by: 'constructor', as: 'dias' }], items: 'vendas' }],
    [{ groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'prototype' }],
    [{ groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas', sum: ['__proto__'] }],
    [{ groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas', count: 'constructor' }],
    [{ groups: [{ by: 'DTACOMP', as: 'totals' }], items: 'vendas' }],
    [{ groups: [{ by: 'a.b', as: 'dias' }], items: 'vendas' }],
    [{ groups: [], items: 'vendas' }],
  ])('groupRows refuses %p with invalid-path', (options) => {
    expect(groupRows(nineSales(), options)).toMatchObject({ ok: false, code: 'invalid-path' });
  });

  test('attachRows refuses forbidden names', () => {
    expect(attachRows([], [], { on: '__proto__', as: 'items' })).toMatchObject({
      ok: false,
      code: 'invalid-path',
    });
    expect(attachRows([], [], { on: 'id', as: 'constructor' })).toMatchObject({
      ok: false,
      code: 'invalid-path',
    });
  });

  test(`more than ${MAX_DATA_ROWS} rows`, () => {
    const rows = Array.from({ length: MAX_DATA_ROWS + 1 }, () => ({ g: 1 }));
    expect(groupRows(rows, { groups: [{ by: 'g', as: 'gs' }], items: 'rows' })).toMatchObject({
      ok: false,
      code: 'limit-exceeded',
    });
    expect(attachRows(rows, [], { on: 'g', as: 'items' })).toMatchObject({
      ok: false,
      code: 'limit-exceeded',
    });
    expect(attachRows([], rows, { on: 'g', as: 'items' })).toMatchObject({
      ok: false,
      code: 'limit-exceeded',
    });
  });

  test('more than 3 group levels', () => {
    const groups = ['a', 'b', 'c', 'd'].map((by) => ({ by, as: `${by}s` }));
    expect(groupRows([{ a: 1, b: 1, c: 1, d: 1 }], { groups, items: 'rows' })).toMatchObject({
      ok: false,
      code: 'limit-exceeded',
    });
  });

  test('rows that are not objects', () => {
    expect(groupRows([1], BY_DATE)).toMatchObject({ ok: false, code: 'type-mismatch' });
    expect(groupRows('rows', BY_DATE)).toMatchObject({ ok: false, code: 'type-mismatch' });
  });

  test('own properties only: inherited keys and getters are not read', () => {
    let ran = false;
    const inherited = Object.create({ DTACOMP: 'x', TOTAL: 5 }) as DataRecord;
    const withGetter = {
      DTACOMP: 'y',
      get TOTAL() {
        ran = true;
        return 7;
      },
    };
    const { data } = unwrap(groupRows([inherited, withGetter], { ...BY_DATE, sum: ['TOTAL'] }));
    expect(ran).toBe(false);
    expect(totals(data).TOTAL).toBe(0);
    expect(list(data, 'dias').map((day) => day.key)).toEqual([undefined, 'y']);
    expect('TOTAL' in list(list(data, 'dias')[1], 'vendas')[0]!).toBe(false);
  });

  test('a row field named __proto__ is not copied', () => {
    const rows = JSON.parse('[{"g":1,"__proto__":{"polluted":true},"v":2}]') as unknown[];
    const { data } = unwrap(groupRows(rows, { groups: [{ by: 'g', as: 'gs' }], items: 'rows' }));
    const row = list(list(data, 'gs')[0], 'rows')[0]!;
    expect(Object.keys(row)).toEqual(['g', 'v']);
    expect(({} as DataRecord).polluted).toBeUndefined();
  });
});

describe('sales-by-date.json', () => {
  test('attachRows then groupRows give the nested data that the fixture schema describes', () => {
    const json = JSON.parse(
      readFileSync(new URL('sales-by-date.json', FIXTURES), 'utf8')
    ) as DataRecord;
    const sales = unwrap(
      attachRows(json.vendas, json.produtos, { on: 'VENDA_ID', as: 'produtos' })
    );
    const grouped = unwrap(groupRows(sales.data, BY_DATE));
    expect(grouped.warnings).toEqual([]);
    const data: DataRecord = {
      company: json.company,
      title: json.title,
      period: json.period,
      ...grouped.data,
      formas: json.formas,
      prazos: json.prazos,
    };

    const dias = list(data, 'dias');
    expect(dias.map((day) => list(day, 'vendas').length)).toEqual([4, 5]);
    expect(dias.map((day) => totals(day).TOTAL)).toEqual([306.94, 804.52]);
    expect({ ...totals(data) }).toEqual({ count: 9, QTD: 23, TOTAL: 1111.46 });
    const productCounts = dias.flatMap((day) =>
      list(day, 'vendas').map((sale) => list(sale, 'produtos').length)
    );
    expect(productCounts).toEqual([1, 2, 2, 2, 1, 0, 2, 1, 1]);

    // Every schema key reaches a value in every element of its lists.
    const schema = readTemplateSchema(
      JSON.parse(readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8'))
    ).schema!;
    const missing: string[] = [];
    for (const field of schema.fields.values()) {
      let current: unknown[] = [data];
      for (const segment of field.segments) {
        current = current.flatMap((value) => {
          const next = (value as DataRecord)[segment.name];
          if (next === undefined) missing.push(field.key);
          return segment.list ? ((next as unknown[]) ?? []) : [next];
        });
      }
    }
    expect(missing).toEqual([]);
  });
});
