// The `dx:` tag grammar and the data path grammar (`template-report-generation` task 2.2).

import { describe, expect, test } from 'bun:test';
import {
  MAX_TEMPLATE_PATH_LENGTH,
  parseTemplateDataPath,
  parseTemplateTag,
  type TemplatePathFailure,
} from '../template-tag.ts';

describe('parseTemplateTag: valid tags', () => {
  const cases: ReadonlyArray<[string, string, boolean, readonly string[]]> = [
    ['dx:field:customer.name', 'field', false, ['customer', 'name']],
    ['dx:list:products', 'list', false, ['products']],
    ['dx:if:order.discount', 'if', false, ['order', 'discount']],
    ['dx:unless:dias', 'unless', false, ['dias']],
    ['dx:image:product.photo', 'image', false, ['product', 'photo']],
    ['dx:field:$.order.number', 'field', true, ['order', 'number']],
    ['dx:field:_private9.A_b', 'field', false, ['_private9', 'A_b']],
    ['dx:sum:vendas.TOTAL', 'sum', false, ['vendas', 'TOTAL']],
    ['dx:count:vendas', 'count', false, ['vendas']],
    ['dx:avg:dias.vendas.TOTAL', 'avg', false, ['dias', 'vendas', 'TOTAL']],
    ['dx:min:$.vendas.TOTAL', 'min', true, ['vendas', 'TOTAL']],
    ['dx:max:vendas.TOTAL', 'max', false, ['vendas', 'TOTAL']],
  ];
  for (const [tag, kind, root, segments] of cases) {
    test(tag, () => {
      const parsed = parseTemplateTag(tag);
      expect(parsed.status).toBe('marker');
      if (parsed.status !== 'marker') return;
      expect(parsed.kind).toBe(kind as never);
      expect(parsed.path.root).toBe(root);
      expect(parsed.path.segments).toEqual(segments);
      expect(parsed.path.text).toBe(tag.slice(tag.indexOf(':', 3) + 1));
    });
  }
});

describe('parseTemplateTag: case sensitivity and prefix', () => {
  test.each(['status', 'DX:field:name', 'Dx:field:name', 'dx', 'dx-field:name', ''])(
    '%p is not a marker',
    (tag) => {
      expect(parseTemplateTag(tag)).toEqual({ status: 'not-marker' });
    }
  );

  test.each([
    ['dx:Field:name', 'Field'],
    ['dx:LIST:items', 'LIST'],
    ['dx:loop:items', 'loop'],
    ['dx::name', ''],
    ['dx:field', 'field'],
    ['dx:fieldname', 'fieldna'],
    ['dx:Sum:vendas.TOTAL', 'Sum'],
    ['dx:total:vendas.TOTAL', 'total'],
  ])('%p has an unknown kind', (tag, kind) => {
    expect(parseTemplateTag(tag)).toEqual({ status: 'unknown-kind', kind });
  });
});

describe('parseTemplateTag: invalid paths', () => {
  const cases: ReadonlyArray<[string, TemplatePathFailure]> = [
    ['dx:field:', 'empty'],
    ['dx:field:item.__proto__', 'forbidden-segment'],
    ['dx:field:__proto__', 'forbidden-segment'],
    ['dx:list:constructor', 'forbidden-segment'],
    ['dx:if:a.prototype.b', 'forbidden-segment'],
    ['dx:field:a..b', 'empty-segment'],
    ['dx:field:.a', 'empty-segment'],
    ['dx:field:a.', 'empty-segment'],
    ['dx:field:$.', 'empty-segment'],
    ['dx:field:$', 'invalid-character'],
    ['dx:field:$a', 'invalid-character'],
    ['dx:field:a.$.b', 'invalid-character'],
    ['dx:field:9lives', 'invalid-character'],
    ['dx:field:a-b', 'invalid-character'],
    ['dx:field:a b', 'invalid-character'],
    ['dx:field:a[0]', 'invalid-character'],
    ['dx:field:products[].price', 'invalid-character'],
    ['dx:field:café', 'invalid-character'],
    ['dx:field:a:b', 'invalid-character'],
    // A comparison is part of the grammar of `if` and `unless` only (spec scenario
    // "Comparison on a field").
    ['dx:field:valor>0', 'invalid-character'],
    ['dx:sum:vendas.TOTAL>0', 'invalid-character'],
    ['dx:list:vendas="x"', 'invalid-character'],
    ['dx:if:<0', 'empty'],
    ['dx:if:a b<0', 'invalid-character'],
  ];
  for (const [tag, reason] of cases) {
    test(`${tag} -> ${reason}`, () => {
      const parsed = parseTemplateTag(tag);
      expect(parsed.status).toBe('invalid-path');
      if (parsed.status === 'invalid-path') expect(parsed.reason).toBe(reason);
    });
  }
});

describe('parseTemplateDataPath: limits', () => {
  function pathOfLength(length: number): string {
    // Eight segments: seven of 31 characters and one that takes the rest.
    const head = Array.from({ length: 7 }, (_, index) => `s${index}`.padEnd(31, 'x'));
    const used = head.reduce((sum, segment) => sum + segment.length + 1, 0);
    return [...head, 'z'.padEnd(length - used, 'y')].join('.');
  }

  test('a path of 256 characters is valid', () => {
    const text = pathOfLength(MAX_TEMPLATE_PATH_LENGTH);
    expect(text.length).toBe(256);
    const parsed = parseTemplateDataPath(text);
    expect(parsed.ok).toBe(true);
  });

  test('a path of 257 characters is too long', () => {
    const text = pathOfLength(MAX_TEMPLATE_PATH_LENGTH + 1);
    expect(text.length).toBe(257);
    expect(parseTemplateDataPath(text)).toEqual({ ok: false, reason: 'too-long' });
  });

  test('a $. prefix counts toward the 256 characters', () => {
    const text = `$.${pathOfLength(MAX_TEMPLATE_PATH_LENGTH - 1)}`;
    expect(text.length).toBe(257);
    expect(parseTemplateDataPath(text)).toEqual({ ok: false, reason: 'too-long' });
  });

  test('eight segments are valid, nine are too many', () => {
    const eight = 'a.b.c.d.e.f.g.h';
    const parsed = parseTemplateDataPath(eight);
    expect(parsed.ok && parsed.path.segments.length).toBe(8);
    expect(parseTemplateDataPath(`${eight}.i`)).toEqual({
      ok: false,
      reason: 'too-many-segments',
    });
  });

  test('a $. prefix does not count as a segment', () => {
    const parsed = parseTemplateDataPath('$.a.b.c.d.e.f.g.h');
    expect(parsed.ok && parsed.path.root).toBe(true);
    expect(parsed.ok && parsed.path.segments.length).toBe(8);
  });

  test('a huge tag is refused without a full scan', () => {
    const huge = `dx:field:${'a'.repeat(1_000_000)}`;
    const started = performance.now();
    const parsed = parseTemplateTag(huge);
    expect(parsed).toEqual({ status: 'invalid-path', kind: 'field', reason: 'too-long' });
    expect(performance.now() - started).toBeLessThan(50);
  });

  test('a long tag with no kind separator is refused in a bounded scan', () => {
    expect(parseTemplateTag(`dx:${'f'.repeat(100_000)}`)).toEqual({
      status: 'unknown-kind',
      kind: 'fffffff',
    });
  });
});

describe('parseTemplateDataPath: output', () => {
  test('the parsed path is frozen', () => {
    const parsed = parseTemplateDataPath('order.total');
    if (!parsed.ok) throw new Error('expected a valid path');
    expect(Object.isFrozen(parsed.path)).toBe(true);
    expect(Object.isFrozen(parsed.path.segments)).toBe(true);
  });

  test('hasOwnProperty and toString are ordinary segment names', () => {
    // Lookup reads own properties only (task 3.1), so these names reach no inherited value.
    expect(parseTemplateDataPath('item.toString').ok).toBe(true);
    expect(parseTemplateDataPath('hasOwnProperty').ok).toBe(true);
  });
});

describe('parseTemplateTag: comparisons', () => {
  test('a number comparison (spec scenario "Number comparison")', () => {
    const parsed = parseTemplateTag('dx:if:valor<0');
    expect(parsed).toMatchObject({
      status: 'marker',
      kind: 'if',
      path: { text: 'valor', segments: ['valor'] },
      comparison: { op: '<', literal: { type: 'number', value: 0, text: '0' } },
    });
  });

  test('a string comparison (spec scenario "String comparison")', () => {
    const parsed = parseTemplateTag('dx:unless:status="CANCELADA"');
    expect(parsed).toMatchObject({
      status: 'marker',
      kind: 'unless',
      path: { text: 'status' },
      comparison: { op: '=', literal: { type: 'string', value: 'CANCELADA' } },
    });
  });

  test('a tag without an operator keeps the truthy test (spec scenario "Truthy test kept")', () => {
    const parsed = parseTemplateTag('dx:if:order.hasDiscount');
    expect(parsed.status).toBe('marker');
    expect(parsed.status === 'marker' && parsed.comparison).toBeUndefined();
  });

  test('a $. path takes a comparison', () => {
    expect(parseTemplateTag('dx:if:$.order.total>=100.5')).toMatchObject({
      status: 'marker',
      path: { root: true, segments: ['order', 'total'] },
      comparison: { op: '>=', literal: { type: 'number', value: 100.5 } },
    });
  });

  test.each([
    ['dx:if:status="ABERTA', 'unclosed-string'],
    ['dx:if:status>"A"', 'ordered-non-number'],
    ['dx:if:valor<', 'no-literal'],
    ['dx:if:valor!0', 'no-operator'],
  ])('%p is an invalid comparison: %p', (tag, reason) => {
    expect(parseTemplateTag(tag)).toMatchObject({
      status: 'invalid-comparison',
      kind: 'if',
      reason,
    });
  });
});

describe('parseTemplateTag: system fields (report-system-fields)', () => {
  test('dx:sys:now is a sys marker (spec scenario "Valid issue time marker")', () => {
    expect(parseTemplateTag('dx:sys:now')).toEqual({
      status: 'marker',
      kind: 'sys',
      path: { text: 'now', root: false, segments: ['now'] },
    });
  });

  test.each(['dx:sys:user', 'dx:sys:Now', 'dx:sys:', 'dx:sys:now.x', 'dx:sys:$.now'])(
    '%p is an unknown system field (spec scenario "Unknown name")',
    (tag) => {
      expect(parseTemplateTag(tag)).toEqual({
        status: 'unknown-system-field',
        kind: 'sys',
        name: tag.slice('dx:sys:'.length),
      });
    }
  );

  test('a long unknown name is cut to the path length cap', () => {
    const parsed = parseTemplateTag(`dx:sys:${'x'.repeat(10_000)}`);
    expect(parsed.status).toBe('unknown-system-field');
    expect(parsed.status === 'unknown-system-field' && parsed.name.length).toBe(
      MAX_TEMPLATE_PATH_LENGTH
    );
  });

  test('a comparison tail is not read for a sys tag', () => {
    expect(parseTemplateTag('dx:sys:now<0').status).toBe('unknown-system-field');
  });
});
