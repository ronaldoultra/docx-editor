// Aggregate fill (`report-template-aggregates`, design D4).
//
// An aggregate reads the data, not the filled document, so the order of list expansion and
// aggregate fill does not matter. The path resolves from the scope of the marker, as a field
// path does, and each segment that reaches a list expands into all items of that list, in
// order. The data is host data and may come from an untrusted API: the walk uses an explicit
// stack, reads own data properties only, checks each list against `maxListElements` before it
// reads the list, and stops when the items it read pass `maxBlocks`.

import { roundTo } from './template-data.ts';
import { ownDataValue, type TemplateScope } from './template-lookup.ts';
import type { TemplateFieldFormat } from './template-schema.ts';
import type { TemplateAggregateKind, TemplateDataPath } from './template-tag.ts';

/** The decimal places of a numeric aggregate whose item field declares none. */
export const DEFAULT_AGGREGATE_DECIMALS = 2;

/** The format of a `count`: a whole number. */
export const COUNT_FORMAT: TemplateFieldFormat = Object.freeze({ type: 'number', decimals: 0 });

/** What one aggregate gives. */
export type TemplateAggregateResult =
  | {
      readonly ok: true;
      /** The value, or null when `avg`, `min`, or `max` read no finite number. */
      readonly value: number | null;
      /** True when a value that is not a finite number was skipped. */
      readonly mismatch: boolean;
    }
  /** A list passed `maxListElements`, or the items read passed `maxBlocks`. */
  | { readonly ok: false; readonly detail: string };

interface StackEntry {
  readonly value: unknown;
  /** The index of the next segment to read. */
  readonly next: number;
  /** True for an item of the list that the last segment reaches: it always counts. */
  readonly item: boolean;
}

export interface TemplateAggregateLimits {
  readonly maxListElements: number;
  readonly maxBlocks: number;
}

/** The decimal places of a numeric aggregate with the format of its item field. */
export function aggregateDecimals(format: TemplateFieldFormat | undefined): number {
  if (format && (format.type === 'number' || format.type === 'currency')) {
    return format.decimals ?? DEFAULT_AGGREGATE_DECIMALS;
  }
  return DEFAULT_AGGREGATE_DECIMALS;
}

/**
 * Compute one aggregate over the data of a scope. `count` gives the items that the path
 * reaches. `sum`, `avg`, `min`, and `max` read finite numbers only, skip any other present
 * value, and round to `decimals`. With no finite number, `sum` gives 0, and the others give
 * null.
 */
export function computeTemplateAggregate(
  kind: TemplateAggregateKind,
  scope: TemplateScope,
  path: TemplateDataPath,
  decimals: number,
  limits: TemplateAggregateLimits
): TemplateAggregateResult {
  const { segments } = path;
  const stack: StackEntry[] = [
    { value: path.root ? scope.root : scope.current, next: 0, item: false },
  ];
  let read = 0;
  let count = 0;
  let numbers = 0;
  let sum = 0;
  let min = Number.POSITIVE_INFINITY;
  let max = Number.NEGATIVE_INFINITY;
  let mismatch = false;

  while (stack.length > 0) {
    const entry = stack.pop()!;
    if (entry.next === segments.length) {
      const { value } = entry;
      if (value === undefined || value === null) {
        if (entry.item) count += 1;
        continue;
      }
      count += 1;
      if (kind === 'count') continue;
      if (typeof value === 'number' && Number.isFinite(value)) {
        numbers += 1;
        sum += value;
        if (value < min) min = value;
        if (value > max) max = value;
      } else {
        mismatch = true;
      }
      continue;
    }

    const lookup = ownDataValue(entry.value, segments[entry.next]!);
    if (!lookup.found) continue;
    const { value } = lookup;
    const next = entry.next + 1;
    if (!Array.isArray(value)) {
      stack.push({ value, next, item: false });
      continue;
    }
    // Check the list before the walk reads it, so the data never sizes the work.
    if (value.length > limits.maxListElements) {
      return { ok: false, detail: `list-over-${limits.maxListElements}` };
    }
    read += value.length;
    if (read > limits.maxBlocks) return { ok: false, detail: `values-over-${limits.maxBlocks}` };
    // Push in reverse, so the items come off the stack in document order.
    for (let index = value.length - 1; index >= 0; index -= 1) {
      stack.push({ value: value[index], next, item: next === segments.length });
    }
  }

  switch (kind) {
    case 'count':
      return { ok: true, value: count, mismatch: false };
    case 'sum':
      return { ok: true, value: roundTo(sum, decimals), mismatch };
    case 'avg':
      return { ok: true, value: numbers === 0 ? null : roundTo(sum / numbers, decimals), mismatch };
    case 'min':
      return { ok: true, value: numbers === 0 ? null : roundTo(min, decimals), mismatch };
    case 'max':
      return { ok: true, value: numbers === 0 ? null : roundTo(max, decimals), mismatch };
  }
}
