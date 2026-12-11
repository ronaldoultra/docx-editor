// System fields of report templates (`report-system-fields`, design D5).
//
// `dx:sys:now` shows the issue time of the report. Fill reads the `issuedAt` option, or the
// local clock, one time before the walk, so every `dx:sys:now` of one fill shows the same
// value. The `@now` schema key gives the date pattern.

import { parseTemplateDatePattern, type TemplateDatePart } from './template-date-pattern.ts';
import {
  formatTemplateDate,
  parseTemplateIsoDate,
  type TemplateDateValue,
} from './template-format.ts';
import type { TemplateSchema } from './template-schema.ts';

/** The pattern of `dx:sys:now` when the schema has no `@now` key. */
export const DEFAULT_ISSUED_AT_PATTERN = 'dd/MM/yyyy HH:mm';

const DEFAULT_ISSUED_AT_PARTS: readonly TemplateDatePart[] = (() => {
  const parsed = parseTemplateDatePattern(DEFAULT_ISSUED_AT_PATTERN);
  if (!parsed.ok) throw new Error('docx-editor: the default issue time pattern does not parse.');
  return parsed.parts;
})();

/** The length of `yyyy-MM-dd`: an `issuedAt` value must be longer, so it holds a time. */
const DATE_ONLY_LENGTH = 10;

/** The local date and time of the machine, as written parts. */
function clockDate(now: Date): TemplateDateValue {
  return {
    year: now.getFullYear(),
    month: now.getMonth() + 1,
    day: now.getDate(),
    hour: now.getHours(),
    minute: now.getMinutes(),
    second: now.getSeconds(),
  };
}

/**
 * The issue time of one fill: the `issuedAt` option, an ISO 8601 date and time, or the local
 * clock when the option is absent. Null when the option is not a valid date and time.
 */
export function resolveIssuedAt(
  issuedAt: unknown,
  clock: () => Date = () => new Date()
): TemplateDateValue | null {
  if (issuedAt === undefined) return clockDate(clock());
  if (typeof issuedAt !== 'string' || issuedAt.length <= DATE_ONLY_LENGTH) return null;
  return parseTemplateIsoDate(issuedAt);
}

/** The text of `dx:sys:now`: the issue time in the `@now` pattern, or the default pattern. */
export function issuedAtText(
  issuedAt: TemplateDateValue,
  schema: TemplateSchema | null,
  locale: string
): string {
  return formatTemplateDate(issuedAt, schema?.now?.patternParts ?? DEFAULT_ISSUED_AT_PARTS, locale);
}
