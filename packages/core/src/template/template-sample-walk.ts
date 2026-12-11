// The bounded walk over sample data that the field catalog and the schema inference share
// (`report-field-catalog` requirement "Untrusted sample data").
//
// Sample data is attacker-controlled. The walk reads own data properties only (it never runs
// a getter or reads an inherited key), skips keys that are not valid path segments, and stops
// at 100 elements per list, 8 path levels, and 2,000 paths.

import { parseTemplateIsoDate } from './template-format.ts';
import { MAX_TEMPLATE_PATH_LENGTH, MAX_TEMPLATE_PATH_SEGMENTS } from './template-tag.ts';

/** The most elements of one list that the walk reads. */
export const MAX_SAMPLE_LIST_ELEMENTS = 100;

/** The most path levels that the walk reads. Equal to the segment cap of a data path. */
export const MAX_SAMPLE_DEPTH = MAX_TEMPLATE_PATH_SEGMENTS;

/** The most distinct paths that the walk records. */
export const MAX_SAMPLE_PATHS = 2_000;

/** The type of one sample value. */
export type SampleValueType = 'text' | 'number' | 'date' | 'boolean' | 'image' | 'list' | 'object';

/** Which limit stopped a walk. */
export type SampleLimit = 'list-elements' | 'depth' | 'paths';

/** A limit stopped the walk. `path` is the first key where it did. */
export interface SampleLimitProblem {
  readonly code: 'limit-exceeded';
  readonly severity: 'warning';
  readonly limit: SampleLimit;
  readonly path: string;
}

/** One path of the sample data. */
export interface SamplePath {
  /** The full key, with `[]` after each list segment that leads to it, such as `dias[].DTACOMP`. */
  readonly key: string;
  /** The key of the path that holds it, or `''` at the root. */
  readonly parent: string;
  readonly name: string;
  /** The type of the first value that gives one, or null when every value was null or empty. */
  readonly type: SampleValueType | null;
  /** Every distinct type of the values, in the order the walk first met them. */
  readonly types: readonly SampleValueType[];
}

export interface SampleWalk {
  /** The paths in the order the walk first met them. A parent comes before its children. */
  readonly paths: ReadonlyMap<string, SamplePath>;
  readonly problems: readonly SampleLimitProblem[];
}

const FORBIDDEN_KEYS: ReadonlySet<string> = new Set(['__proto__', 'constructor', 'prototype']);
const IMAGE_TYPES: ReadonlySet<string> = new Set(['image/png', 'image/jpeg', 'image/gif']);

function ownValue(record: object, key: string | number): unknown {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);
  return descriptor && 'value' in descriptor ? descriptor.value : undefined;
}

function isPlainRecord(value: unknown): value is object {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** True for a key that is one valid path segment: `[A-Za-z_][A-Za-z0-9_]*`, not forbidden. */
export function isSampleKey(key: string): boolean {
  if (key.length === 0 || key.length > MAX_TEMPLATE_PATH_LENGTH || FORBIDDEN_KEYS.has(key)) {
    return false;
  }
  for (let index = 0; index < key.length; index += 1) {
    const code = key.charCodeAt(index);
    const letter =
      (code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a) || code === 0x5f;
    const digit = code >= 0x30 && code <= 0x39;
    if (!letter && !(digit && index > 0)) return false;
  }
  return true;
}

/** True for an object with own `bytes` (a typed array) and an image `contentType`. */
function isImageValue(value: object): boolean {
  const contentType = ownValue(value, 'contentType');
  return (
    typeof contentType === 'string' &&
    IMAGE_TYPES.has(contentType) &&
    ArrayBuffer.isView(ownValue(value, 'bytes'))
  );
}

/** The type of one value, or null for a value that gives no type (null, undefined, ''). */
export function sampleValueType(value: unknown): SampleValueType | null {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? 'number' : 'text';
  if (typeof value === 'boolean') return 'boolean';
  if (typeof value === 'string') return parseTemplateIsoDate(value) === null ? 'text' : 'date';
  if (Array.isArray(value)) return 'list';
  if (typeof value === 'object') return isImageValue(value) ? 'image' : 'object';
  return 'text';
}

interface MutablePath {
  key: string;
  parent: string;
  name: string;
  type: SampleValueType | null;
  types: SampleValueType[];
}

/** Walk sample data within the limits. A root that is not a plain object gives no paths. */
export function walkSample(sample: unknown): SampleWalk {
  const paths = new Map<string, MutablePath>();
  const problems: SampleLimitProblem[] = [];
  const reported = new Set<SampleLimit>();
  let stopped = false;

  const report = (limit: SampleLimit, path: string) => {
    if (reported.has(limit)) return;
    reported.add(limit);
    problems.push(Object.freeze({ code: 'limit-exceeded', severity: 'warning', limit, path }));
  };

  // `prefix` is the key of the record's path with a trailing `[]` or `.` already applied;
  // `parent` is the key of the path that holds the record; `depth` counts its segments.
  const walkRecord = (record: object, prefix: string, parent: string, depth: number): void => {
    for (const name of Object.keys(record)) {
      if (stopped) return;
      if (!isSampleKey(name)) continue;
      if (depth + 1 > MAX_SAMPLE_DEPTH) {
        report('depth', `${prefix}${name}`);
        return;
      }
      if (prefix.length + name.length > MAX_TEMPLATE_PATH_LENGTH + 2 * MAX_SAMPLE_DEPTH) continue;
      visit(ownValue(record, name), `${prefix}${name}`, parent, name, depth + 1);
    }
  };

  const visit = (
    value: unknown,
    key: string,
    parent: string,
    name: string,
    depth: number
  ): void => {
    const type = sampleValueType(value);
    let path = paths.get(key);
    if (!path) {
      if (paths.size >= MAX_SAMPLE_PATHS) {
        report('paths', key);
        stopped = true;
        return;
      }
      path = { key, parent, name, type: null, types: [] };
      paths.set(key, path);
    }
    if (type === null) return;
    if (path.type === null) path.type = type;
    if (!path.types.includes(type)) path.types.push(type);

    if (type === 'object') {
      walkRecord(value as object, `${key}.`, key, depth);
    } else if (type === 'list') {
      const list = value as readonly unknown[];
      const length = Math.min(list.length, MAX_SAMPLE_LIST_ELEMENTS);
      if (list.length > MAX_SAMPLE_LIST_ELEMENTS) report('list-elements', key);
      for (let index = 0; index < length && !stopped; index += 1) {
        const element = ownValue(list, index);
        if (isPlainRecord(element) && sampleValueType(element) === 'object') {
          walkRecord(element, `${key}[].`, key, depth);
        }
      }
    }
  };

  if (isPlainRecord(sample) && sampleValueType(sample) === 'object') {
    walkRecord(sample, '', '', 0);
  }

  const frozen = new Map<string, SamplePath>();
  for (const [key, path] of paths)
    frozen.set(key, Object.freeze({ ...path, types: Object.freeze(path.types) }));
  return { paths: frozen, problems: Object.freeze(problems) };
}
