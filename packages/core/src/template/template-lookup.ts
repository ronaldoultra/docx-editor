// Data lookup for template fill (`report-template-fill`, requirements "Lists repeat their
// prototype", "Conditional content", and "Fill limits").
//
// A marker path resolves against the current list element, or against the root data object
// when it starts with `$.`. The data is host data and may come from an untrusted API, so a
// lookup reads own data properties only: it never runs a getter and never reads an inherited
// key such as `toString`. The path parser already refuses `__proto__`, `constructor`, and
// `prototype`; the lookup refuses them again so a hand-built path cannot reach a prototype.

import type { TemplateDataPath } from './template-tag.ts';

/** Segment names that could reach an object prototype. Never read. */
const FORBIDDEN_SEGMENTS: ReadonlySet<string> = new Set(['__proto__', 'constructor', 'prototype']);

/** Where a path resolves: the root data object and the element of the innermost list. */
export interface TemplateScope {
  readonly root: unknown;
  /** The current list element. Equal to `root` outside every list. */
  readonly current: unknown;
}

/** The scope at the top of a template, outside every list. */
export function rootScope(data: unknown): TemplateScope {
  return Object.freeze({ root: data, current: data });
}

/** The scope inside one element of a list. */
export function elementScope(scope: TemplateScope, element: unknown): TemplateScope {
  return Object.freeze({ root: scope.root, current: element });
}

/** The result of a lookup. `found` is false when a segment has no own data property. */
export type TemplateLookup =
  { readonly found: true; readonly value: unknown } | { readonly found: false };

const NOT_FOUND: TemplateLookup = Object.freeze({ found: false });

/** An own data property of an object or an array. Never a getter, never an inherited key. */
export function ownDataValue(holder: unknown, key: string): TemplateLookup {
  if (typeof holder !== 'object' || holder === null) return NOT_FOUND;
  if (FORBIDDEN_SEGMENTS.has(key)) return NOT_FOUND;
  const descriptor = Object.getOwnPropertyDescriptor(holder, key);
  if (!descriptor || !('value' in descriptor)) return NOT_FOUND;
  return { found: true, value: descriptor.value };
}

/**
 * Resolve a data path in a scope. A `$.` path starts at the root data object; any other path
 * starts at the current element. Each segment reads one own data property.
 */
export function lookupTemplateValue(scope: TemplateScope, path: TemplateDataPath): TemplateLookup {
  let value: unknown = path.root ? scope.root : scope.current;
  for (const segment of path.segments) {
    const next = ownDataValue(value, segment);
    if (!next.found) return NOT_FOUND;
    value = next.value;
  }
  return { found: true, value };
}

/**
 * True when a value has content for a field: found, and not `undefined` or `null`. A field
 * with no value is empty and adds `missing-value`.
 */
export function hasTemplateValue(lookup: TemplateLookup): lookup is {
  readonly found: true;
  readonly value: unknown;
} {
  return lookup.found && lookup.value !== undefined && lookup.value !== null;
}

/**
 * The truthiness of a `dx:if` or `dx:unless` value. A value is falsy when it is missing,
 * `null`, `false`, `0`, `NaN`, an empty string, or an empty array. Every other value, an
 * empty object too, is truthy.
 */
export function isTemplateTruthy(lookup: TemplateLookup): boolean {
  if (!lookup.found) return false;
  const { value } = lookup;
  if (value === undefined || value === null || value === false || value === '') return false;
  if (typeof value === 'number') return value !== 0 && !Number.isNaN(value);
  if (typeof value === 'bigint') return value !== 0n;
  if (Array.isArray(value)) return value.length > 0;
  return true;
}
