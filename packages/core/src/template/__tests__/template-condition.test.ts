// The comparison tail of `dx:if` and `dx:unless` (`report-designer-priorities` task 3.2):
// every operator, every literal type, and every refusal of `report-template-comparisons`.

import { describe, expect, test } from 'bun:test';
import {
  MAX_COMPARISON_NUMBER_LENGTH,
  MAX_COMPARISON_STRING_LENGTH,
  evaluateTemplateComparison,
  parseTemplateComparison,
  templateComparisonText,
  type TemplateComparison,
  type TemplateComparisonFailure,
} from '../template-condition.ts';

const comparisonOf = (tail: string): TemplateComparison => {
  const parsed = parseTemplateComparison(tail);
  if (!parsed.ok) throw new Error(`${tail}: ${parsed.reason}`);
  return parsed.comparison;
};

const found = (value: unknown) => ({ found: true as const, value });

describe('parseTemplateComparison: operators', () => {
  test.each([
    ['=1', '='],
    ['!=1', '!='],
    ['<1', '<'],
    ['<=1', '<='],
    ['>1', '>'],
    ['>=1', '>='],
  ])('%p reads the operator %p', (tail, op) => {
    expect(comparisonOf(tail).op).toBe(op as never);
  });
});

describe('parseTemplateComparison: literals', () => {
  test.each([
    ['=0', 0, '0'],
    ['=-12.5', -12.5, '-12.5'],
    ['=007', 7, '007'],
    ['<1000000', 1_000_000, '1000000'],
  ])('%p is the number %p', (tail, value, text) => {
    expect(comparisonOf(tail).literal).toEqual({ type: 'number', value, text });
  });

  test('true and false are booleans', () => {
    expect(comparisonOf('=true').literal).toEqual({ type: 'boolean', value: true });
    expect(comparisonOf('!=false').literal).toEqual({ type: 'boolean', value: false });
  });

  test('a quoted string', () => {
    expect(comparisonOf('="CANCELADA"').literal).toEqual({ type: 'string', value: 'CANCELADA' });
    expect(comparisonOf('!=""').literal).toEqual({ type: 'string', value: '' });
    expect(comparisonOf('="a b<=c"').literal).toEqual({ type: 'string', value: 'a b<=c' });
  });

  test('the parsed comparison is frozen', () => {
    const comparison = comparisonOf('="x"');
    expect(Object.isFrozen(comparison)).toBe(true);
    expect(Object.isFrozen(comparison.literal)).toBe(true);
  });

  test('the tag text of a comparison reads back the same', () => {
    for (const tail of ['<0', '>=-1.25', '="CANCELADA"', '!=true', '=false']) {
      expect(templateComparisonText(comparisonOf(tail))).toBe(tail);
    }
  });
});

describe('parseTemplateComparison: refusals', () => {
  const cases: ReadonlyArray<[string, TemplateComparisonFailure]> = [
    ['', 'no-operator'],
    ['0', 'no-operator'],
    ['!0', 'no-operator'],
    ['=', 'no-literal'],
    ['<=', 'no-literal'],
    ['==1', 'invalid-literal'],
    ['=<1', 'invalid-literal'],
    ['= 1', 'invalid-literal'],
    ['=1 ', 'invalid-literal'],
    ['=1.', 'invalid-literal'],
    ['=.5', 'invalid-literal'],
    ['=1e3', 'invalid-literal'],
    ['=+1', 'invalid-literal'],
    ['=-', 'invalid-literal'],
    ['=0x10', 'invalid-literal'],
    ['=TRUE', 'invalid-literal'],
    ['=CANCELADA', 'invalid-literal'],
    ['="ABERTA', 'unclosed-string'],
    ['="a"b"', 'invalid-literal'],
    ['="a" ', 'invalid-literal'],
    ['>"A"', 'ordered-non-number'],
    ['<=true', 'ordered-non-number'],
    ['>=false', 'ordered-non-number'],
  ];
  for (const [tail, reason] of cases) {
    test(`${JSON.stringify(tail)} -> ${reason}`, () => {
      expect(parseTemplateComparison(tail)).toEqual({ ok: false, reason });
    });
  }

  test('a number of 32 characters is valid, 33 is too long', () => {
    const longest = `=${'9'.repeat(MAX_COMPARISON_NUMBER_LENGTH)}`;
    expect(parseTemplateComparison(longest).ok).toBe(true);
    expect(parseTemplateComparison(`${longest}9`)).toEqual({
      ok: false,
      reason: 'literal-too-long',
    });
  });

  test('a string of 64 code units is valid, 65 is too long', () => {
    const value = 'é'.repeat(MAX_COMPARISON_STRING_LENGTH);
    expect(comparisonOf(`="${value}"`).literal).toEqual({ type: 'string', value });
    expect(parseTemplateComparison(`="${value}x"`)).toEqual({
      ok: false,
      reason: 'literal-too-long',
    });
  });

  test('a huge tail is refused in a bounded scan', () => {
    expect(parseTemplateComparison(`="${'a'.repeat(1_000_000)}`)).toEqual({
      ok: false,
      reason: 'literal-too-long',
    });
    expect(parseTemplateComparison(`=${'1'.repeat(1_000_000)}`)).toEqual({
      ok: false,
      reason: 'literal-too-long',
    });
  });
});

describe('evaluateTemplateComparison', () => {
  test('numbers compare by numeric order', () => {
    const cases: ReadonlyArray<[string, number, boolean]> = [
      ['<0', -12.5, true],
      ['<0', 0, false],
      ['<=0', 0, true],
      ['>0', 0.01, true],
      ['>=10', 9.99, false],
      ['=10', 10, true],
      ['!=10', 10, false],
      ['!=10', 11, true],
    ];
    for (const [tail, value, expected] of cases) {
      expect(evaluateTemplateComparison(comparisonOf(tail), found(value))).toBe(expected);
    }
  });

  test('strings compare by exact code unit equality', () => {
    const equal = comparisonOf('="CANCELADA"');
    expect(evaluateTemplateComparison(equal, found('CANCELADA'))).toBe(true);
    expect(evaluateTemplateComparison(equal, found('cancelada'))).toBe(false);
    expect(evaluateTemplateComparison(comparisonOf('!="X"'), found('Y'))).toBe(true);
  });

  test('booleans compare with true and false', () => {
    expect(evaluateTemplateComparison(comparisonOf('=true'), found(true))).toBe(true);
    expect(evaluateTemplateComparison(comparisonOf('=false'), found(true))).toBe(false);
    expect(evaluateTemplateComparison(comparisonOf('!=false'), found(true))).toBe(true);
  });

  test('a missing or null value makes every comparison false (spec scenario "Missing value")', () => {
    for (const tail of ['<0', '!=0', '="A"', '!="A"', '=true', '!=true']) {
      const comparison = comparisonOf(tail);
      expect(evaluateTemplateComparison(comparison, { found: false })).toBe(false);
      expect(evaluateTemplateComparison(comparison, found(null))).toBe(false);
      expect(evaluateTemplateComparison(comparison, found(undefined))).toBe(false);
    }
  });

  test('a value of another type is a type mismatch', () => {
    expect(evaluateTemplateComparison(comparisonOf('<0'), found('-12,50'))).toBe('type-mismatch');
    expect(evaluateTemplateComparison(comparisonOf('<0'), found(Number.NaN))).toBe('type-mismatch');
    expect(evaluateTemplateComparison(comparisonOf('="1"'), found(1))).toBe('type-mismatch');
    expect(evaluateTemplateComparison(comparisonOf('=true'), found(1))).toBe('type-mismatch');
    expect(evaluateTemplateComparison(comparisonOf('=true'), found('true'))).toBe('type-mismatch');
  });
});
