// The field catalog, the scope filter, and the schema inference (`report-template-designer`
// tasks 2.1 to 2.3): one test per scenario of "Field catalog from a schema and sample data",
// "Schema type wins over the sample type", "Fields in scope", "Infer a schema from sample
// data", and "Untrusted sample data".

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { fieldCatalog, fieldsInScope, type TemplateFieldCatalog } from '../template-catalog.ts';
import { attachRows, groupRows, type DataRecord, type DataResult } from '../template-data.ts';
import { inferSchema } from '../template-infer-schema.ts';
import { readTemplateSchema, type TemplateSchema } from '../template-schema.ts';

const FIXTURES = new URL('./fixtures/', import.meta.url);

function schemaOf(fields: Record<string, unknown>): TemplateSchema {
  const read = readTemplateSchema({ version: 1, fields });
  if (!read.schema || read.problems.length > 0) throw new Error('bad test schema');
  return read.schema;
}

const typesOf = (catalog: TemplateFieldCatalog) =>
  Object.fromEntries([...catalog.entries.values()].map((entry) => [entry.key, entry.type]));

function unwrap<T>(result: DataResult<T>): T {
  if (!result.ok) throw new Error(`refused: ${result.code}`);
  return result.data;
}

/** `sales-by-date.json` prepared as the fixture template reads it. */
function salesData(): DataRecord {
  const json = JSON.parse(
    readFileSync(new URL('sales-by-date.json', FIXTURES), 'utf8')
  ) as DataRecord;
  const sales = unwrap(attachRows(json.vendas, json.produtos, { on: 'VENDA_ID', as: 'produtos' }));
  const grouped = unwrap(
    groupRows(sales, {
      groups: [{ by: 'DTACOMP', as: 'dias' }],
      items: 'vendas',
      sum: ['QTD', 'TOTAL'],
    })
  );
  return {
    company: json.company,
    title: json.title,
    period: json.period,
    ...grouped,
    formas: json.formas,
    prazos: json.prazos,
  };
}

function salesSchema(): TemplateSchema {
  const json: unknown = JSON.parse(
    readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8')
  );
  return readTemplateSchema(json).schema!;
}

describe('fieldCatalog: "Field catalog from a schema and sample data"', () => {
  test('paths from sample data', () => {
    const catalog = fieldCatalog(null, {
      company: 'A',
      dias: [{ DTACOMP: '2026-12-01', vendas: [{ TOTAL: 10 }] }],
    });
    expect(typesOf(catalog)).toEqual({
      company: 'text',
      dias: 'list',
      'dias[].DTACOMP': 'date',
      'dias[].vendas': 'list',
      'dias[].vendas[].TOTAL': 'number',
    });
    const total = catalog.entries.get('dias[].vendas[].TOTAL')!;
    expect({ scope: total.scope, path: total.path, source: total.source }).toEqual({
      scope: 'dias[].vendas[]',
      path: 'TOTAL',
      source: 'sample',
    });
    expect(catalog.entries.get('company')!.scope).toBe('');
    // A list's children are the paths of its elements.
    expect(catalog.roots.map((entry) => entry.key)).toEqual(['company', 'dias']);
    expect(catalog.entries.get('dias')!.children.map((entry) => entry.key)).toEqual([
      'dias[].DTACOMP',
      'dias[].vendas',
    ]);
    expect(catalog.problems).toEqual([]);
  });

  test('schema and sample agree', () => {
    const catalog = fieldCatalog(
      schemaOf({ 'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' } }),
      { dias: [{ vendas: [{ TOTAL: 10 }] }] }
    );
    const total = catalog.entries.get('dias[].vendas[].TOTAL')!;
    expect(total.type).toBe('currency');
    expect(total.format).toEqual({ type: 'currency', currency: 'BRL' });
    expect(total.source).toBe('both');
    expect(total.notes).toEqual([]);
    expect(catalog.entries.get('dias')!.source).toBe('both');
  });

  test('schema path with no sample value', () => {
    const catalog = fieldCatalog(schemaOf({ 'customer.active': { type: 'boolean' } }), {
      company: 'A',
    });
    expect(catalog.entries.get('customer.active')).toMatchObject({
      type: 'boolean',
      source: 'schema',
      notes: [],
    });
    expect(catalog.entries.get('customer')).toMatchObject({ type: 'object', source: 'schema' });
    expect(catalog.entries.get('company')!.source).toBe('sample');
  });
});

describe('fieldCatalog: "Schema type wins over the sample type"', () => {
  test('sample does not match the schema', () => {
    const catalog = fieldCatalog(schemaOf({ 'period.start': { type: 'date' } }), {
      period: { start: 42 },
    });
    expect(catalog.entries.get('period.start')).toMatchObject({
      type: 'date',
      notes: [{ code: 'type-mismatch', expected: 'date', found: 'number' }],
    });
  });

  test('a sample-only path gets the inferred type', () => {
    const catalog = fieldCatalog(schemaOf({ a: { type: 'text' } }), { b: true });
    expect(catalog.entries.get('b')).toMatchObject({ type: 'boolean', source: 'sample' });
  });
});

describe('fieldsInScope: "Fields in scope"', () => {
  const catalog = fieldCatalog(salesSchema(), salesData());

  test('scope of a sale row (spec scenario)', () => {
    const small = fieldCatalog(null, {
      company: 'A',
      dias: [{ DTACOMP: '2026-12-01', vendas: [{ TOTAL: 10, produtos: [{ CODIGO: 'X' }] }] }],
    });
    const paths = fieldsInScope(small, 'dias[].vendas[]').map((field) => field.path);
    expect(paths).toEqual(['TOTAL', 'produtos', '$.company', '$.dias']);
  });

  test('scope of a sale row in sales-by-date.json', () => {
    const fields = fieldsInScope(catalog, 'dias[].vendas[]');
    const paths = fields.map((field) => field.path);
    expect(paths).toContain('TOTAL');
    expect(paths).toContain('produtos');
    expect(paths).toContain('$.company');
    expect(paths).toContain('$.period.start');
    // Each sale row holds its own DTACOMP; the day's DTACOMP is an outer list path.
    const keys = fields.map((field) => field.entry.key);
    expect(keys).toContain('dias[].vendas[].DTACOMP');
    expect(keys).not.toContain('dias[].DTACOMP');
    expect(keys.some((key) => key.startsWith('dias[].totals'))).toBe(false);
    // Paths inside a list of the scope wait for that list's own scope.
    expect(paths.some((path) => path.includes('CODIGO'))).toBe(false);
  });

  test('root scope', () => {
    const paths = fieldsInScope(catalog, '').map((field) => field.path);
    expect(paths).toContain('company');
    expect(paths).toContain('dias');
    expect(paths).toContain('period.start');
    expect(paths.some((path) => path.startsWith('dias['))).toBe(false);
    expect(paths.some((path) => path.startsWith('$.'))).toBe(false);
  });

  test('the sales fixture agrees with its schema', () => {
    const mismatches = [...catalog.entries.values()].filter((entry) => entry.notes.length > 0);
    expect(mismatches.map((entry) => entry.key)).toEqual([]);
    expect(catalog.entries.get('dias[].vendas[].produtos[].UNITARIO')!.source).toBe('both');
  });
});

describe('inferSchema: "Infer a schema from sample data"', () => {
  test('infer types', () => {
    const { schema, problems } = inferSchema({
      total: 1.5,
      date: '2026-12-01',
      paid: true,
      name: 'A',
      logo: { bytes: new Uint8Array([0x89, 0x50]), contentType: 'image/png' },
    });
    expect(schema).toEqual({
      version: 1,
      fields: {
        total: { type: 'number' },
        date: { type: 'date', pattern: 'dd/MM/yyyy' },
        paid: { type: 'boolean' },
        name: { type: 'text' },
        logo: { type: 'image' },
      },
    });
    expect(problems).toEqual([]);
  });

  test('mixed list elements', () => {
    const sample = { items: [{ QTD: null }, { QTD: 2 }, { QTD: '2' }] };
    expect(inferSchema(sample).schema.fields['items[].QTD']).toEqual({ type: 'number' });
    expect(fieldCatalog(null, sample).entries.get('items[].QTD')).toMatchObject({
      type: 'number',
      notes: [{ code: 'type-mismatch', expected: 'number', found: 'text' }],
    });
  });

  test('readTemplateSchema accepts the schema of sales-by-date.json', () => {
    const { schema, problems } = inferSchema(salesData());
    expect(problems).toEqual([]);
    const read = readTemplateSchema(JSON.parse(JSON.stringify(schema)));
    expect(read.problems).toEqual([]);
    expect(read.schema!.fields.get('dias[].vendas[].produtos[].TOTAL')!.format).toEqual({
      type: 'number',
    });
    expect(read.schema!.fields.get('dias[].DTACOMP')!.format).toMatchObject({
      type: 'date',
      pattern: 'dd/MM/yyyy',
    });
    // Lists and objects declare no field of their own.
    expect(read.schema!.fields.has('dias')).toBe(false);
    expect(read.schema!.fields.has('period')).toBe(false);
  });
});

describe('"Untrusted sample data"', () => {
  test('forbidden key', () => {
    const sample = JSON.parse('{ "__proto__": { "polluted": 1 }, "ok": 1 }') as object;
    const catalog = fieldCatalog(null, sample);
    expect([...catalog.entries.keys()]).toEqual(['ok']);
    expect(Object.keys(inferSchema(sample).schema.fields)).toEqual(['ok']);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  test('keys that are not path segments and getters are skipped', () => {
    let ran = false;
    const sample = {
      'a.b': 1,
      '1x': 2,
      é: 3,
      constructor: 4,
      get trap() {
        ran = true;
        return 5;
      },
    };
    const catalog = fieldCatalog(null, sample);
    expect(ran).toBe(false);
    // A getter gives no value: the path exists with no sample type.
    expect([...catalog.entries.keys()]).toEqual(['trap']);
    expect(catalog.entries.get('trap')!.type).toBe('text');
  });

  test('an inherited key is not read', () => {
    const sample = Object.create({ inherited: 1 }) as Record<string, unknown>;
    sample.own = 2;
    expect([...fieldCatalog(null, sample).entries.keys()]).toEqual(['own']);
  });

  test('large list', () => {
    const items = Array.from({ length: 50_000 }, (_, index) =>
      index < 100 ? { a: 1 } : { [`late${index}`]: 1 }
    );
    const catalog = fieldCatalog(null, { items });
    expect([...catalog.entries.keys()]).toEqual(['items', 'items[].a']);
    expect(catalog.problems).toEqual([
      { code: 'limit-exceeded', severity: 'warning', limit: 'list-elements', path: 'items' },
    ]);
  });

  test('depth limit', () => {
    let deep: Record<string, unknown> = { leaf: 1 };
    for (let level = 0; level < 10; level += 1) deep = { n: deep };
    const catalog = fieldCatalog(null, deep);
    expect(Math.max(...[...catalog.entries.keys()].map((key) => key.split('.').length))).toBe(8);
    expect(catalog.problems).toMatchObject([{ code: 'limit-exceeded', limit: 'depth' }]);
    expect(inferSchema(deep).problems).toMatchObject([{ limit: 'depth' }]);
  });

  test('path limit', () => {
    const wide = Object.fromEntries(Array.from({ length: 3_000 }, (_, i) => [`k${i}`, i]));
    const catalog = fieldCatalog(null, wide);
    expect(catalog.entries.size).toBe(2_000);
    expect(catalog.problems).toEqual([
      { code: 'limit-exceeded', severity: 'warning', limit: 'paths', path: 'k2000' },
    ]);
  });

  test('a root that is not an object gives an empty catalog', () => {
    expect(fieldCatalog(null, [1, 2]).entries.size).toBe(0);
    expect(fieldCatalog(null, 'x').entries.size).toBe(0);
    expect(inferSchema(null).schema.fields).toEqual({});
  });
});
