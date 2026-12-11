// Data lookup and value formatting (`template-report-generation` task 3.1).

import { describe, expect, test } from 'bun:test';
import {
  formatTemplateValue,
  parseTemplateIsoDate,
  resolveTemplateLocale,
} from '../template-format.ts';
import {
  elementScope,
  hasTemplateValue,
  isTemplateTruthy,
  lookupTemplateValue,
  rootScope,
} from '../template-lookup.ts';
import { readTemplateSchema, type TemplateFieldFormat } from '../template-schema.ts';
import { parseTemplateDataPath, type TemplateDataPath } from '../template-tag.ts';

function path(text: string): TemplateDataPath {
  const parsed = parseTemplateDataPath(text);
  if (!parsed.ok) throw new Error(`bad path ${text}`);
  return parsed.path;
}

function formatOf(definition: unknown): TemplateFieldFormat {
  const { schema } = readTemplateSchema({ version: 1, fields: { 'a.b': definition } });
  const field = schema?.fields.get('a.b');
  if (!field) throw new Error('bad field');
  return field.format;
}

/** `Intl` puts a no-break space between the currency sign and the amount. */
const nbsp = (text: string) => text.replaceAll(' ', ' ');

describe('lookupTemplateValue', () => {
  const data = {
    company: { name: 'Acme' },
    products: [{ name: 'Pen', price: 2 }],
  };

  test('reads a nested path from the root', () => {
    expect(lookupTemplateValue(rootScope(data), path('company.name'))).toEqual({
      found: true,
      value: 'Acme',
    });
  });

  test('a relative path reads the current element; `$.` reads the root', () => {
    const scope = elementScope(rootScope(data), data.products[0]);
    expect(lookupTemplateValue(scope, path('name'))).toEqual({ found: true, value: 'Pen' });
    expect(lookupTemplateValue(scope, path('$.company.name'))).toEqual({
      found: true,
      value: 'Acme',
    });
    expect(lookupTemplateValue(scope, path('company')).found).toBe(false);
  });

  test('an inherited toString is not a value', () => {
    const lookup = lookupTemplateValue(rootScope(data), path('company.toString'));
    expect(lookup.found).toBe(false);
    expect(hasTemplateValue(lookup)).toBe(false);
  });

  test('a getter never runs', () => {
    let ran = false;
    const record = {
      get secret() {
        ran = true;
        return 'x';
      },
    };
    expect(lookupTemplateValue(rootScope(record), path('secret')).found).toBe(false);
    expect(ran).toBe(false);
  });

  test('a hand-built path with __proto__ finds nothing', () => {
    const hostile: TemplateDataPath = { text: '__proto__', root: false, segments: ['__proto__'] };
    expect(lookupTemplateValue(rootScope({}), hostile).found).toBe(false);
  });

  test('null and undefined are found but have no value', () => {
    const scope = rootScope({ a: null, b: undefined });
    expect(hasTemplateValue(lookupTemplateValue(scope, path('a')))).toBe(false);
    expect(hasTemplateValue(lookupTemplateValue(scope, path('b')))).toBe(false);
  });
});

describe('isTemplateTruthy', () => {
  const truthy = (value: unknown) => isTemplateTruthy({ found: true, value });

  test('falsy values', () => {
    expect(isTemplateTruthy({ found: false })).toBe(false);
    for (const value of [undefined, null, false, 0, Number.NaN, '', [], 0n]) {
      expect(truthy(value)).toBe(false);
    }
  });

  test('truthy values', () => {
    for (const value of [true, 1, -1, 'x', '0', [0], {}, 1n]) expect(truthy(value)).toBe(true);
  });
});

describe('formatTemplateValue', () => {
  test('currency in pt-BR', () => {
    const format = formatOf({ type: 'currency', currency: 'BRL' });
    expect(formatTemplateValue(1234.5, format, 'pt-BR')).toEqual({
      ok: true,
      text: nbsp('R$ 1.234,50'),
    });
  });

  test('number with declared decimals', () => {
    expect(formatTemplateValue(1234.5, formatOf({ type: 'number', decimals: 2 }), 'pt-BR')).toEqual(
      { ok: true, text: '1.234,50' }
    );
    expect(formatTemplateValue(0.125, formatOf({ type: 'number', decimals: 0 }), 'en-US')).toEqual({
      ok: true,
      text: '0',
    });
  });

  test('date pattern', () => {
    const format = formatOf({ type: 'date', pattern: 'dd/MM/yyyy' });
    expect(formatTemplateValue('2026-12-01', format, 'pt-BR')).toEqual({
      ok: true,
      text: '01/12/2026',
    });
  });

  test('date-time keeps its wall-clock time', () => {
    const format = formatOf({ type: 'date', pattern: 'd MMMM yy, HH:mm:ss' });
    expect(formatTemplateValue('2026-03-05T07:08:09.123-03:00', format, 'en-US')).toEqual({
      ok: true,
      text: '5 March 26, 07:08:09',
    });
  });

  test('date with no pattern uses dd/MM/yyyy', () => {
    expect(formatTemplateValue('2026-12-01', formatOf({ type: 'date' }), 'pt-BR')).toEqual({
      ok: true,
      text: '01/12/2026',
    });
  });

  test('boolean labels', () => {
    const format = formatOf({ type: 'boolean', trueLabel: 'Sim', falseLabel: 'Não' });
    expect(formatTemplateValue(true, format, 'pt-BR')).toEqual({ ok: true, text: 'Sim' });
    expect(formatTemplateValue(false, format, 'pt-BR')).toEqual({ ok: true, text: 'Não' });
  });

  test('text with no schema entry', () => {
    expect(formatTemplateValue('Ana', undefined, 'pt-BR')).toEqual({ ok: true, text: 'Ana' });
    expect(formatTemplateValue(42, undefined, 'pt-BR')).toEqual({ ok: true, text: '42' });
    expect(formatTemplateValue({}, undefined, 'pt-BR').ok).toBe(false);
  });

  test('type-mismatch', () => {
    const currency = formatOf({ type: 'currency', currency: 'BRL' });
    expect(formatTemplateValue('abc', currency, 'pt-BR')).toMatchObject({
      ok: false,
      code: 'type-mismatch',
    });
    expect(formatTemplateValue(Number.NaN, currency, 'pt-BR').ok).toBe(false);
    expect(formatTemplateValue('01/12/2026', formatOf({ type: 'date' }), 'pt-BR').ok).toBe(false);
    expect(formatTemplateValue('yes', formatOf({ type: 'boolean' }), 'pt-BR').ok).toBe(false);
    expect(formatTemplateValue('x', formatOf({ type: 'image' }), 'pt-BR').ok).toBe(false);
  });
});

describe('parseTemplateIsoDate', () => {
  test('rejects invalid dates and other text', () => {
    for (const text of [
      '2026-02-29',
      '2026-13-01',
      '2026-1-01',
      '2026-12-01T24:00',
      '2026-12-01T10:00:00.',
      '2026-12-01T10:00+3',
      '2026-12-01x',
      `2026-12-01T10:00:00.${'1'.repeat(80)}`,
    ]) {
      expect(parseTemplateIsoDate(text)).toBeNull();
    }
    expect(parseTemplateIsoDate('2024-02-29')).not.toBeNull();
    expect(parseTemplateIsoDate('2026-12-01T10:00:00Z')).not.toBeNull();
  });
});

describe('resolveTemplateLocale', () => {
  test('options, then schema, then pt-BR', () => {
    expect(resolveTemplateLocale('en-us', 'de-DE')).toBe('en-US');
    expect(resolveTemplateLocale(undefined, 'de-DE')).toBe('de-DE');
    expect(resolveTemplateLocale('not a locale!', undefined)).toBe('pt-BR');
  });
});
