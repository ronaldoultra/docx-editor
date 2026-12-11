// The date pattern grammar of template schemas (design D6).
//
// A pattern is a closed set of tokens (`d dd M MM MMM MMMM yy yyyy H HH mm ss`) and literal
// characters that are not ASCII letters. Any other letter is an error, so a pattern cannot
// smuggle in a format feature the fill does not implement. The parser scans each character
// once, with no regex.

/** The date tokens a pattern can hold. */
export type TemplateDateToken =
  'd' | 'dd' | 'M' | 'MM' | 'MMM' | 'MMMM' | 'yy' | 'yyyy' | 'H' | 'HH' | 'mm' | 'ss';

const TOKENS: ReadonlySet<string> = new Set<TemplateDateToken>([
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

/** One part of a parsed pattern. */
export type TemplateDatePart =
  | { readonly kind: 'token'; readonly token: TemplateDateToken }
  | { readonly kind: 'literal'; readonly text: string };

/** The longest date pattern, in UTF-16 code units. */
export const MAX_DATE_PATTERN_LENGTH = 64;

export type TemplateDatePatternParse =
  | { readonly ok: true; readonly parts: readonly TemplateDatePart[] }
  | { readonly ok: false; readonly reason: 'empty' | 'too-long' | 'invalid-token' };

function isAsciiLetter(code: number): boolean {
  return (code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a);
}

/** Parse a date pattern such as `dd/MM/yyyy` or `dd.MM.yy HH:mm`. */
export function parseTemplateDatePattern(pattern: string): TemplateDatePatternParse {
  if (pattern.length === 0) return { ok: false, reason: 'empty' };
  if (pattern.length > MAX_DATE_PATTERN_LENGTH) return { ok: false, reason: 'too-long' };

  const parts: TemplateDatePart[] = [];
  let index = 0;
  while (index < pattern.length) {
    const code = pattern.charCodeAt(index);
    let end = index + 1;
    if (isAsciiLetter(code)) {
      while (end < pattern.length && pattern.charCodeAt(end) === code) end += 1;
      const token = pattern.slice(index, end);
      if (!TOKENS.has(token)) return { ok: false, reason: 'invalid-token' };
      parts.push(Object.freeze({ kind: 'token', token: token as TemplateDateToken }));
    } else {
      while (end < pattern.length && !isAsciiLetter(pattern.charCodeAt(end))) end += 1;
      parts.push(Object.freeze({ kind: 'literal', text: pattern.slice(index, end) }));
    }
    index = end;
  }
  return { ok: true, parts: Object.freeze(parts) };
}
