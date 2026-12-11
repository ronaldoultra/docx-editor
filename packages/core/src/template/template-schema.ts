// The template schema reader (`report-template-model`, requirement "Template schema").
//
// A schema is a JSON object beside the template:
//
//   {
//     "version": 1,
//     "locale": "pt-BR",
//     "fields": {
//       "order.total": { "type": "currency", "currency": "BRL" },
//       "products[].price": { "type": "number", "decimals": 2 },
//       "dias[].DTACOMP": { "type": "date", "pattern": "dd/MM/yyyy" },
//       "order.paid": { "type": "boolean", "trueLabel": "Sim", "falseLabel": "Não" },
//       "@now": { "type": "date", "pattern": "dd/MM/yyyy HH:mm" }
//     }
//   }
//
// The schema is attacker-controlled. The reader reads own data properties only (it never runs
// a getter or reads an inherited key), keeps the fields in a `Map`, and caps the field count,
// the key length, and every string option.

import {
  MAX_TEMPLATE_PATH_LENGTH,
  MAX_TEMPLATE_PATH_SEGMENTS,
  parseTemplateDataPath,
} from './template-tag.ts';
import { parseTemplateDatePattern, type TemplateDatePart } from './template-date-pattern.ts';

/**
 * The schema key of the issue time format, read by `dx:sys:now`. A data path cannot hold `@`,
 * so the key never matches a data field.
 */
export const TEMPLATE_NOW_SCHEMA_KEY = '@now';

/** The value types a schema field can declare. */
export type TemplateFieldType = 'text' | 'number' | 'currency' | 'date' | 'boolean' | 'image';

/** The most fields a schema can declare. Equal to the marker cap of a template. */
export const MAX_SCHEMA_FIELDS = 10_000;

/** The longest boolean label, in UTF-16 code units. */
export const MAX_BOOLEAN_LABEL_LENGTH = 256;

/** The most decimal places a `number` or `currency` field can declare. */
export const MAX_DECIMALS = 20;

/** The format of one field, by type. */
export type TemplateFieldFormat =
  | { readonly type: 'text' }
  | { readonly type: 'number'; readonly decimals?: number }
  | { readonly type: 'currency'; readonly currency: string; readonly decimals?: number }
  | {
      readonly type: 'date';
      readonly pattern?: string;
      readonly patternParts?: readonly TemplateDatePart[];
    }
  | { readonly type: 'boolean'; readonly trueLabel?: string; readonly falseLabel?: string }
  | { readonly type: 'image' };

/** One segment of a schema key. `list` is true for a `name[]` segment. */
export interface TemplateSchemaSegment {
  readonly name: string;
  readonly list: boolean;
}

/** One field of a schema. */
export interface TemplateSchemaField {
  /** The key as written, such as `products[].price`. */
  readonly key: string;
  readonly segments: readonly TemplateSchemaSegment[];
  readonly format: TemplateFieldFormat;
}

export interface TemplateSchema {
  readonly version: 1;
  readonly locale?: string;
  /** The valid fields, by key, in the order the schema lists them. */
  readonly fields: ReadonlyMap<string, TemplateSchemaField>;
  /** The format of `dx:sys:now`, from the `@now` key. Absent without a valid key. */
  readonly now?: TemplateDateFormat;
}

/** The format of a `date` field. */
export type TemplateDateFormat = Extract<TemplateFieldFormat, { readonly type: 'date' }>;

/** A schema problem. `path` is the field key, or the root member, it concerns. */
export interface TemplateSchemaProblem {
  /** `system-field-type`: the `@now` key declares a type other than `date`. */
  readonly code: 'invalid-schema' | 'system-field-type';
  readonly severity: 'error';
  readonly path: string;
  /** A short reason. Not a user-facing message. */
  readonly detail: string;
}

export interface TemplateSchemaRead {
  /** The schema with every valid field, or null when the root is not a valid schema. */
  readonly schema: TemplateSchema | null;
  readonly problems: readonly TemplateSchemaProblem[];
}

const FIELD_OPTIONS: Readonly<Record<TemplateFieldType, readonly string[]>> = {
  text: ['type'],
  number: ['type', 'decimals'],
  currency: ['type', 'currency', 'decimals'],
  date: ['type', 'pattern'],
  boolean: ['type', 'trueLabel', 'falseLabel'],
  image: ['type'],
};

function isFieldType(value: unknown): value is TemplateFieldType {
  return (
    value === 'text' ||
    value === 'number' ||
    value === 'currency' ||
    value === 'date' ||
    value === 'boolean' ||
    value === 'image'
  );
}

function isPlainRecord(value: unknown): value is object {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * An own data property, or undefined. Never runs a getter and never reads an inherited key,
 * so `toString` or a polluted prototype cannot supply a value.
 */
function ownValue(record: object, key: string): unknown {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);
  return descriptor && 'value' in descriptor ? descriptor.value : undefined;
}

function hasOwn(record: object, key: string): boolean {
  return Object.prototype.hasOwnProperty.call(record, key);
}

/**
 * Parse a schema key such as `dias[].vendas[].TOTAL`: data path segments, each optionally
 * marked as a list with `[]`. The last segment cannot be a list, and `$.` is not allowed:
 * every key is a full path from the root.
 */
export function parseSchemaKey(
  key: string
):
  | { readonly ok: true; readonly segments: readonly TemplateSchemaSegment[] }
  | { readonly ok: false } {
  // Each `[]` adds two characters, at most one per segment.
  if (key.length === 0 || key.length > MAX_TEMPLATE_PATH_LENGTH + 2 * MAX_TEMPLATE_PATH_SEGMENTS) {
    return { ok: false };
  }
  const names: string[] = [];
  const segments: TemplateSchemaSegment[] = [];
  let start = 0;
  for (let index = 0; index <= key.length; index += 1) {
    if (index < key.length && key.charCodeAt(index) !== 0x2e) continue;
    const raw = key.slice(start, index);
    const list = raw.endsWith('[]');
    const name = list ? raw.slice(0, -2) : raw;
    names.push(name);
    segments.push(Object.freeze({ name, list }));
    start = index + 1;
    if (segments.length > MAX_TEMPLATE_PATH_SEGMENTS) return { ok: false };
  }
  if (segments.at(-1)?.list) return { ok: false };
  // The names must form a valid data path: identifiers, no forbidden segment, and no `$`.
  const path = parseTemplateDataPath(names.join('.'));
  if (!path.ok || path.path.root) return { ok: false };
  return { ok: true, segments: Object.freeze(segments) };
}

function isDecimals(value: unknown): value is number {
  return (
    typeof value === 'number' && Number.isInteger(value) && value >= 0 && value <= MAX_DECIMALS
  );
}

function isCurrencyCode(value: unknown): value is string {
  if (typeof value !== 'string' || value.length !== 3) return false;
  for (let index = 0; index < 3; index += 1) {
    const code = value.charCodeAt(index);
    if (code < 0x41 || code > 0x5a) return false;
  }
  return true;
}

function isLabel(value: unknown): value is string {
  return typeof value === 'string' && value.length <= MAX_BOOLEAN_LABEL_LENGTH;
}

/** A canonical BCP 47 tag, or null. `Intl` does the parsing, so no regex runs on the tag. */
function canonicalLocale(value: unknown): string | null {
  if (typeof value !== 'string' || value.length === 0 || value.length > 64) return null;
  try {
    return Intl.getCanonicalLocales(value)[0] ?? null;
  } catch {
    return null;
  }
}

type FieldRead =
  | { readonly ok: true; readonly format: TemplateFieldFormat }
  | { readonly ok: false; readonly detail: string };

function readFieldFormat(definition: unknown): FieldRead {
  if (!isPlainRecord(definition)) return { ok: false, detail: 'definition-not-object' };
  const type = ownValue(definition, 'type');
  if (!isFieldType(type)) return { ok: false, detail: 'unknown-type' };

  const allowed = FIELD_OPTIONS[type];
  for (const option of Object.keys(definition)) {
    if (!allowed.includes(option))
      return { ok: false, detail: `unknown-option:${option.slice(0, 32)}` };
  }

  switch (type) {
    case 'text':
    case 'image':
      return { ok: true, format: { type } };
    case 'number': {
      const decimals = ownValue(definition, 'decimals');
      if (decimals !== undefined && !isDecimals(decimals))
        return { ok: false, detail: 'bad-decimals' };
      return { ok: true, format: decimals === undefined ? { type } : { type, decimals } };
    }
    case 'currency': {
      const currency = ownValue(definition, 'currency');
      if (!isCurrencyCode(currency)) return { ok: false, detail: 'bad-currency' };
      const decimals = ownValue(definition, 'decimals');
      if (decimals !== undefined && !isDecimals(decimals))
        return { ok: false, detail: 'bad-decimals' };
      return {
        ok: true,
        format: decimals === undefined ? { type, currency } : { type, currency, decimals },
      };
    }
    case 'date': {
      if (!hasOwn(definition, 'pattern')) return { ok: true, format: { type } };
      const pattern = ownValue(definition, 'pattern');
      if (typeof pattern !== 'string') return { ok: false, detail: 'bad-pattern' };
      const parsed = parseTemplateDatePattern(pattern);
      if (!parsed.ok) return { ok: false, detail: `bad-pattern:${parsed.reason}` };
      return { ok: true, format: { type, pattern, patternParts: parsed.parts } };
    }
    case 'boolean': {
      const trueLabel = ownValue(definition, 'trueLabel');
      const falseLabel = ownValue(definition, 'falseLabel');
      if (trueLabel !== undefined && !isLabel(trueLabel)) return { ok: false, detail: 'bad-label' };
      if (falseLabel !== undefined && !isLabel(falseLabel))
        return { ok: false, detail: 'bad-label' };
      return {
        ok: true,
        format: {
          type,
          ...(trueLabel === undefined ? {} : { trueLabel }),
          ...(falseLabel === undefined ? {} : { falseLabel }),
        },
      };
    }
  }
}

/**
 * Read a template schema from a parsed JSON value. Returns every valid field and one
 * `invalid-schema` problem for each invalid part. A root that is not an object with
 * `version: 1` and a `fields` object gives a null schema.
 */
export function readTemplateSchema(value: unknown): TemplateSchemaRead {
  const problems: TemplateSchemaProblem[] = [];
  const fail = (path: string, detail: string) => {
    problems.push(Object.freeze({ code: 'invalid-schema', severity: 'error', path, detail }));
  };

  if (!isPlainRecord(value)) {
    fail('', 'root-not-object');
    return { schema: null, problems };
  }
  if (ownValue(value, 'version') !== 1) {
    fail('version', 'unsupported-version');
    return { schema: null, problems };
  }

  let locale: string | undefined;
  if (hasOwn(value, 'locale')) {
    const canonical = canonicalLocale(ownValue(value, 'locale'));
    if (canonical === null) fail('locale', 'bad-locale');
    else locale = canonical;
  }

  const fieldsValue = ownValue(value, 'fields');
  if (!isPlainRecord(fieldsValue)) {
    fail('fields', 'fields-not-object');
    return { schema: null, problems };
  }

  const fields = new Map<string, TemplateSchemaField>();
  let now: TemplateDateFormat | undefined;
  const keys = Object.keys(fieldsValue);
  if (keys.length > MAX_SCHEMA_FIELDS) fail('fields', 'too-many-fields');
  for (const key of keys.slice(0, MAX_SCHEMA_FIELDS)) {
    if (key === TEMPLATE_NOW_SCHEMA_KEY) {
      const format = readFieldFormat(ownValue(fieldsValue, key));
      if (!format.ok) fail(key, format.detail);
      else if (format.format.type !== 'date') {
        problems.push(
          Object.freeze({
            code: 'system-field-type',
            severity: 'error',
            path: key,
            detail: format.format.type,
          })
        );
      } else now = Object.freeze(format.format);
      continue;
    }
    // A key from a hostile file can be long; problems carry a bounded copy.
    const shown = key.slice(0, MAX_TEMPLATE_PATH_LENGTH + 2 * MAX_TEMPLATE_PATH_SEGMENTS);
    const parsedKey = parseSchemaKey(key);
    if (!parsedKey.ok) {
      fail(shown, 'invalid-key');
      continue;
    }
    const format = readFieldFormat(ownValue(fieldsValue, key));
    if (!format.ok) {
      fail(shown, format.detail);
      continue;
    }
    fields.set(
      key,
      Object.freeze({ key, segments: parsedKey.segments, format: Object.freeze(format.format) })
    );
  }

  const schema: TemplateSchema = Object.freeze({
    version: 1,
    ...(locale === undefined ? {} : { locale }),
    fields,
    ...(now === undefined ? {} : { now }),
  });
  return { schema, problems: Object.freeze(problems) };
}
