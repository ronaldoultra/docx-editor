// The comparison tail of `dx:if` and `dx:unless` (`report-template-comparisons`, design D3).
//
// After the data path, a condition tag can hold one operator and one literal, with no spaces:
// `dx:if:valor<0` or `dx:unless:status="CANCELADA"`. The tail comes from a DOCX that the sender
// controls, so the parser scans it once, by character code, with no regex, and caps each
// literal before it reads it.

import type { TemplateLookup } from './template-lookup.ts';

/** The operators of a comparison. */
export type TemplateComparisonOperator = '=' | '!=' | '<' | '<=' | '>' | '>=';

/** The literal of a comparison. */
export type TemplateComparisonLiteral =
  | {
      readonly type: 'number';
      readonly value: number;
      /** The number as written, such as `-12.50`. */
      readonly text: string;
    }
  | { readonly type: 'string'; readonly value: string }
  | { readonly type: 'boolean'; readonly value: boolean };

/** A parsed comparison: the value at the marker path `op` the literal. */
export interface TemplateComparison {
  readonly op: TemplateComparisonOperator;
  readonly literal: TemplateComparisonLiteral;
}

/** Why a comparison tail does not parse. */
export type TemplateComparisonFailure =
  | 'no-operator'
  | 'no-literal'
  | 'invalid-literal'
  | 'literal-too-long'
  | 'unclosed-string'
  | 'ordered-non-number';

export type TemplateComparisonParse =
  | { readonly ok: true; readonly comparison: TemplateComparison }
  | { readonly ok: false; readonly reason: TemplateComparisonFailure };

/** The longest number literal, in characters, with its sign. */
export const MAX_COMPARISON_NUMBER_LENGTH = 32;

/** The longest string literal, in UTF-16 code units, between its quotes. */
export const MAX_COMPARISON_STRING_LENGTH = 64;

const CODE_EQUALS = 0x3d;
const CODE_BANG = 0x21;
const CODE_LESS = 0x3c;
const CODE_GREATER = 0x3e;
const CODE_QUOTE = 0x22;
const CODE_MINUS = 0x2d;
const CODE_DOT = 0x2e;

/** True for the first character of an operator: `=`, `!`, `<`, or `>`. */
export function isComparisonOperatorStart(code: number): boolean {
  return code === CODE_EQUALS || code === CODE_BANG || code === CODE_LESS || code === CODE_GREATER;
}

function isDigit(code: number): boolean {
  return code >= 0x30 && code <= 0x39;
}

function failure(reason: TemplateComparisonFailure): TemplateComparisonParse {
  return { ok: false, reason };
}

/** The operator at the start of `tail`, longest match first, and its length. */
function operatorOf(tail: string): { op: TemplateComparisonOperator; length: number } | null {
  const first = tail.charCodeAt(0);
  const second = tail.charCodeAt(1);
  if (second === CODE_EQUALS) {
    if (first === CODE_LESS) return { op: '<=', length: 2 };
    if (first === CODE_GREATER) return { op: '>=', length: 2 };
    if (first === CODE_BANG) return { op: '!=', length: 2 };
  }
  if (first === CODE_EQUALS) return { op: '=', length: 1 };
  if (first === CODE_LESS) return { op: '<', length: 1 };
  if (first === CODE_GREATER) return { op: '>', length: 1 };
  return null;
}

/** A number literal `-?digits(.digits)?`, or null. */
function numberLiteral(text: string): TemplateComparisonLiteral | null {
  let index = text.charCodeAt(0) === CODE_MINUS ? 1 : 0;
  const integerStart = index;
  while (index < text.length && isDigit(text.charCodeAt(index))) index += 1;
  if (index === integerStart) return null;
  if (index < text.length) {
    if (text.charCodeAt(index) !== CODE_DOT) return null;
    index += 1;
    const fractionStart = index;
    while (index < text.length && isDigit(text.charCodeAt(index))) index += 1;
    if (index === fractionStart || index < text.length) return null;
  }
  const value = Number(text);
  return Number.isFinite(value) ? { type: 'number', value, text } : null;
}

/**
 * Parse the tail of a condition tag: one operator, then one literal. A literal is a number
 * `-?digits(.digits)?` of at most 32 characters, `true`, `false`, or a string of at most 64
 * code units in double quotes that holds no double quote. `<`, `<=`, `>`, and `>=` take a
 * number only.
 */
export function parseTemplateComparison(tail: string): TemplateComparisonParse {
  const operator = operatorOf(tail);
  if (!operator) return failure('no-operator');
  const text = tail.slice(operator.length);
  if (text.length === 0) return failure('no-literal');

  let literal: TemplateComparisonLiteral | null;
  if (text.charCodeAt(0) === CODE_QUOTE) {
    // Look for the closing quote only as far as the longest string, so the scan is bounded.
    const limit = Math.min(text.length, MAX_COMPARISON_STRING_LENGTH + 2);
    let close = -1;
    for (let index = 1; index < limit; index += 1) {
      if (text.charCodeAt(index) === CODE_QUOTE) {
        close = index;
        break;
      }
    }
    if (close < 0) {
      return failure(
        text.length > MAX_COMPARISON_STRING_LENGTH + 1 ? 'literal-too-long' : 'unclosed-string'
      );
    }
    if (close !== text.length - 1) return failure('invalid-literal');
    literal = { type: 'string', value: text.slice(1, close) };
  } else if (text === 'true' || text === 'false') {
    literal = { type: 'boolean', value: text === 'true' };
  } else {
    if (text.length > MAX_COMPARISON_NUMBER_LENGTH) return failure('literal-too-long');
    literal = numberLiteral(text);
    if (!literal) return failure('invalid-literal');
  }

  const ordered = operator.op !== '=' && operator.op !== '!=';
  if (ordered && literal.type !== 'number') return failure('ordered-non-number');
  return {
    ok: true,
    comparison: Object.freeze({ op: operator.op, literal: Object.freeze(literal) }),
  };
}

/** The tail text of a comparison, as a tag writes it, such as `<0` or `="CANCELADA"`. */
export function templateComparisonText(comparison: TemplateComparison): string {
  const { literal } = comparison;
  const text =
    literal.type === 'number'
      ? literal.text
      : literal.type === 'string'
        ? `"${literal.value}"`
        : String(literal.value);
  return `${comparison.op}${text}`;
}

/**
 * A readable form of a condition, such as `valor < 0` or `status = "CANCELADA"`, for a
 * control title or a design view label.
 */
export function templateComparisonLabel(path: string, comparison: TemplateComparison): string {
  const tail = templateComparisonText(comparison);
  return `${path} ${comparison.op} ${tail.slice(comparison.op.length)}`;
}

/**
 * The result of a comparison over a looked-up value. A missing or `null` value gives `false`.
 * A value whose type does not match the literal gives `type-mismatch`, which is also false.
 */
export function evaluateTemplateComparison(
  comparison: TemplateComparison,
  lookup: TemplateLookup
): boolean | 'type-mismatch' {
  if (!lookup.found || lookup.value === undefined || lookup.value === null) return false;
  const { value } = lookup;
  const { op, literal } = comparison;
  switch (literal.type) {
    case 'number': {
      if (typeof value !== 'number' || !Number.isFinite(value)) return 'type-mismatch';
      switch (op) {
        case '=':
          return value === literal.value;
        case '!=':
          return value !== literal.value;
        case '<':
          return value < literal.value;
        case '<=':
          return value <= literal.value;
        case '>':
          return value > literal.value;
        case '>=':
          return value >= literal.value;
      }
      return false;
    }
    case 'string':
      if (typeof value !== 'string') return 'type-mismatch';
      return op === '=' ? value === literal.value : value !== literal.value;
    case 'boolean':
      if (typeof value !== 'boolean') return 'type-mismatch';
      return op === '=' ? value === literal.value : value !== literal.value;
  }
}
