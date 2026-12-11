// The template schema reader and the date pattern grammar (`template-report-generation` task
// 2.5).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { parseTemplateDatePattern } from '../template-date-pattern.ts';
import { parseSchemaKey, readTemplateSchema } from '../template-schema.ts';

const schemaWith = (fields: Record<string, unknown>, extra: Record<string, unknown> = {}) => ({
  version: 1,
  ...extra,
  fields,
});

function readOne(definition: unknown) {
  const { schema, problems } = readTemplateSchema(schemaWith({ 'order.value': definition }));
  return { field: schema?.fields.get('order.value'), problems };
}

describe('readTemplateSchema: field types', () => {
  test('text', () => {
    expect(readOne({ type: 'text' })).toEqual({
      field: { key: 'order.value', segments: expect.any(Array), format: { type: 'text' } },
      problems: [],
    });
  });

  test('number with and without decimals', () => {
    expect(readOne({ type: 'number' }).field?.format).toEqual({ type: 'number' });
    expect(readOne({ type: 'number', decimals: 2 }).field?.format).toEqual({
      type: 'number',
      decimals: 2,
    });
  });

  test('currency (spec scenario "Currency field definition")', () => {
    const { schema, problems } = readTemplateSchema(
      schemaWith({ 'order.total': { type: 'currency', currency: 'BRL' } })
    );
    expect(problems).toEqual([]);
    expect(schema?.fields.get('order.total')?.format).toEqual({
      type: 'currency',
      currency: 'BRL',
    });
  });

  test('date with a pattern, and without one', () => {
    const { field, problems } = readOne({ type: 'date', pattern: 'dd/MM/yyyy' });
    expect(problems).toEqual([]);
    expect(field?.format).toEqual({
      type: 'date',
      pattern: 'dd/MM/yyyy',
      patternParts: [
        { kind: 'token', token: 'dd' },
        { kind: 'literal', text: '/' },
        { kind: 'token', token: 'MM' },
        { kind: 'literal', text: '/' },
        { kind: 'token', token: 'yyyy' },
      ],
    });
    expect(readOne({ type: 'date' }).field?.format).toEqual({ type: 'date' });
  });

  test('boolean with labels', () => {
    expect(readOne({ type: 'boolean', trueLabel: 'Sim', falseLabel: 'Não' }).field?.format).toEqual(
      { type: 'boolean', trueLabel: 'Sim', falseLabel: 'Não' }
    );
  });

  test('image', () => {
    expect(readOne({ type: 'image' }).field?.format).toEqual({ type: 'image' });
  });
});

describe('readTemplateSchema: invalid fields', () => {
  test.each([
    [{ type: 'money' }, 'unknown-type'],
    [{}, 'unknown-type'],
    ['text', 'definition-not-object'],
    [{ type: 'number', decimals: 2.5 }, 'bad-decimals'],
    [{ type: 'number', decimals: -1 }, 'bad-decimals'],
    [{ type: 'number', decimals: 21 }, 'bad-decimals'],
    [{ type: 'currency' }, 'bad-currency'],
    [{ type: 'currency', currency: 'brl' }, 'bad-currency'],
    [{ type: 'currency', currency: 'REAL' }, 'bad-currency'],
    [{ type: 'date', pattern: 'dd/MM/yyyy hh:mm' }, 'bad-pattern:invalid-token'],
    [{ type: 'date', pattern: 'dd de MMMM' }, 'bad-pattern:invalid-token'],
    [{ type: 'date', pattern: '' }, 'bad-pattern:empty'],
    [{ type: 'date', pattern: 42 }, 'bad-pattern'],
    [{ type: 'boolean', trueLabel: 1 }, 'bad-label'],
    [{ type: 'boolean', falseLabel: 'x'.repeat(257) }, 'bad-label'],
    [{ type: 'text', decimals: 2 }, 'unknown-option:decimals'],
    [{ type: 'number', decimal: 2 }, 'unknown-option:decimal'],
  ])('%p -> %s', (definition, detail) => {
    const { field, problems } = readOne(definition);
    expect(field).toBeUndefined();
    expect(problems).toEqual([
      { code: 'invalid-schema', severity: 'error', path: 'order.value', detail },
    ]);
  });

  test('an invalid field does not hide the valid ones', () => {
    const { schema, problems } = readTemplateSchema(
      schemaWith({ a: { type: 'text' }, b: { type: 'money' }, c: { type: 'number' } })
    );
    expect([...schema!.fields.keys()]).toEqual(['a', 'c']);
    expect(problems.map((problem) => problem.path)).toEqual(['b']);
  });
});

describe('readTemplateSchema: keys', () => {
  test('list paths', () => {
    const { schema, problems } = readTemplateSchema(
      schemaWith({
        'products[].price': { type: 'number' },
        'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
      })
    );
    expect(problems).toEqual([]);
    expect(schema!.fields.get('products[].price')?.segments).toEqual([
      { name: 'products', list: true },
      { name: 'price', list: false },
    ]);
    expect(schema!.fields.get('dias[].vendas[].TOTAL')?.segments.map((s) => s.list)).toEqual([
      true,
      true,
      false,
    ]);
  });

  test.each([
    'products[]',
    'products[].',
    '$.order.total',
    'a..b',
    'a[]b.c',
    'a[0].b',
    'a.b.c.d.e.f.g.h.i',
    'order.__proto__',
    'constructor',
    '',
    'x'.repeat(300),
  ])('%p is an invalid key', (key) => {
    expect(parseSchemaKey(key).ok).toBe(false);
  });

  test('a __proto__ key from JSON.parse is an own key, and it is refused', () => {
    const value = JSON.parse(
      '{"version":1,"fields":{"__proto__":{"type":"text"},"a":{"type":"text"}}}'
    );
    const { schema, problems } = readTemplateSchema(value);
    expect([...schema!.fields.keys()]).toEqual(['a']);
    expect(problems).toEqual([
      { code: 'invalid-schema', severity: 'error', path: '__proto__', detail: 'invalid-key' },
    ]);
    expect(({} as Record<string, unknown>).type).toBeUndefined();
  });
});

describe('readTemplateSchema: own properties only', () => {
  test('an inherited type is not read', () => {
    const definition = Object.create({ type: 'number' }) as object;
    expect(readOne(definition).problems[0]?.detail).toBe('unknown-type');
  });

  test('inherited fields are not read', () => {
    const fields = Object.create({ inherited: { type: 'text' } }) as object;
    const { schema, problems } = readTemplateSchema({ version: 1, fields });
    expect(problems).toEqual([]);
    expect(schema!.fields.size).toBe(0);
  });

  test('a getter is not run', () => {
    let ran = false;
    const definition = {
      get type() {
        ran = true;
        return 'text';
      },
    };
    expect(readOne(definition).problems[0]?.detail).toBe('unknown-type');
    expect(ran).toBe(false);
  });

  test('an inherited version is not read', () => {
    const root = Object.create({ version: 1 }) as Record<string, unknown>;
    root.fields = {};
    expect(readTemplateSchema(root)).toEqual({
      schema: null,
      problems: [
        {
          code: 'invalid-schema',
          severity: 'error',
          path: 'version',
          detail: 'unsupported-version',
        },
      ],
    });
  });
});

describe('readTemplateSchema: root', () => {
  test.each([
    [null, '', 'root-not-object'],
    [[], '', 'root-not-object'],
    [{ fields: {} }, 'version', 'unsupported-version'],
    [{ version: 2, fields: {} }, 'version', 'unsupported-version'],
    [{ version: '1', fields: {} }, 'version', 'unsupported-version'],
    [{ version: 1 }, 'fields', 'fields-not-object'],
    [{ version: 1, fields: [] }, 'fields', 'fields-not-object'],
  ])('%p', (value, path, detail) => {
    expect(readTemplateSchema(value)).toEqual({
      schema: null,
      problems: [{ code: 'invalid-schema', severity: 'error', path, detail }],
    });
  });

  test('a locale is canonicalized', () => {
    expect(readTemplateSchema(schemaWith({}, { locale: 'pt-br' })).schema?.locale).toBe('pt-BR');
  });

  test('a bad locale is a problem, and the schema still reads', () => {
    const { schema, problems } = readTemplateSchema(schemaWith({}, { locale: 'not a locale!' }));
    expect(schema?.locale).toBeUndefined();
    expect(problems).toEqual([
      { code: 'invalid-schema', severity: 'error', path: 'locale', detail: 'bad-locale' },
    ]);
  });

  test('more than 10,000 fields', () => {
    const fields: Record<string, unknown> = {};
    for (let index = 0; index <= 10_000; index += 1) fields[`f${index}`] = { type: 'text' };
    const { schema, problems } = readTemplateSchema(schemaWith(fields));
    expect(schema!.fields.size).toBe(10_000);
    expect(problems.map((problem) => problem.detail)).toEqual(['too-many-fields']);
  });
});

describe('parseTemplateDatePattern', () => {
  test('every token of the closed set', () => {
    const parsed = parseTemplateDatePattern('d dd M MM MMM MMMM yy yyyy H HH mm ss');
    expect(parsed.ok).toBe(true);
    if (!parsed.ok) return;
    expect(parsed.parts.filter((part) => part.kind === 'token').map((part) => part.token)).toEqual([
      'd',
      'dd',
      'M',
      'MM',
      'MMM',
      'MMMM',
      'yy',
      'yyyy',
      'H',
      'HH',
      'mm',
      'ss',
    ]);
  });

  test.each(['ddd', 'MMMMM', 'y', 'yyy', 'm', 's', 'h', 'a', 'E', 'dd/MM/yyyy T'])(
    '%p holds a letter outside the token set',
    (pattern) => {
      expect(parseTemplateDatePattern(pattern)).toEqual({ ok: false, reason: 'invalid-token' });
    }
  );

  test('a pattern longer than 64 characters', () => {
    expect(parseTemplateDatePattern('d/'.repeat(33))).toEqual({ ok: false, reason: 'too-long' });
  });

  test('literal text between tokens is kept as one part', () => {
    const parsed = parseTemplateDatePattern('HH:mm, dd.MM');
    expect(
      parsed.ok && parsed.parts.map((part) => (part.kind === 'token' ? part.token : part.text))
    ).toEqual(['HH', ':', 'mm', ', ', 'dd', '.', 'MM']);
  });
});

describe('sales-by-date.schema.json', () => {
  test('the fixture schema reads with no problem', () => {
    const value: unknown = JSON.parse(
      readFileSync(new URL('./fixtures/sales-by-date.schema.json', import.meta.url), 'utf8')
    );
    const { schema, problems } = readTemplateSchema(value);
    expect(problems).toEqual([]);
    expect(schema?.locale).toBe('pt-BR');
    expect(schema?.fields.get('dias[].vendas[].produtos[].TOTAL')?.format).toEqual({
      type: 'currency',
      currency: 'BRL',
    });
  });
});
