// Data helpers for banded reports (design D12): `groupRows` and `attachRows`.
//
// Report designers group a flat dataset and sum inside the report. Templates hold no
// expressions, so the host prepares the data with these two pure functions instead:
//
//   const sales = attachRows(vendas, produtos, { on: 'VENDA_ID', as: 'produtos' });
//   const grouped = groupRows(sales.data, {
//     groups: [{ by: 'DTACOMP', as: 'dias' }],
//     items: 'vendas',
//     sum: ['QTD', 'TOTAL'],
//   });
//
// The input is host data, which may come from an untrusted API. Both functions read own data
// properties only (never a getter or an inherited key), never change their input, return new
// objects with no prototype, refuse the names `__proto__`, `constructor`, and `prototype`,
// and cap the input size.

import { parseTemplateDataPath } from './template-tag.ts';

/** The most rows either helper reads, per input list. */
export const MAX_DATA_ROWS = 200_000;

/** The most group levels `groupRows` builds. */
export const MAX_GROUP_LEVELS = 3;

/** The most decimal places a sum can round to. */
export const MAX_SUM_DECIMALS = 20;

/** Field names that could reach an object prototype. Never read, never copied. */
const FORBIDDEN_NAMES: ReadonlySet<string> = new Set(['__proto__', 'constructor', 'prototype']);

/** Names a group sets itself. */
const RESERVED_GROUP_NAMES: ReadonlySet<string> = new Set(['key', 'totals']);

/** A data object the helpers return. It has no prototype, so it has no inherited key. */
export type DataRecord = Record<string, unknown>;

export interface GroupLevel {
  /** The field whose value starts a new group when it changes from the previous row. */
  readonly by: string;
  /** The name of the list of groups at this level. */
  readonly as: string;
}

export interface GroupRowsOptions {
  /** The group levels, outermost first. One to three levels. */
  readonly groups: readonly GroupLevel[];
  /** The name of the list of rows in each innermost group. */
  readonly items: string;
  /** The numeric fields to sum in each group and in the grand totals. */
  readonly sum?: readonly string[];
  /** The name of the row count in `totals`. `count` by default. */
  readonly count?: string;
  /** The decimal places of each sum. 2 by default. */
  readonly decimals?: number;
}

export interface AttachRowsOptions {
  /** The field whose value links a child row to its parent rows. */
  readonly on: string;
  /** The name of the list of child rows on each parent. */
  readonly as: string;
}

/** A sum field that held a value that is not a finite number in some rows. */
export interface DataWarning {
  readonly code: 'type-mismatch';
  readonly field: string;
  /** How many rows held such a value. Each counted as 0. */
  readonly rows: number;
  /** The index of the first such row in the input. */
  readonly firstRow: number;
}

export type DataRefusalCode = 'limit-exceeded' | 'invalid-path' | 'type-mismatch';

export type DataResult<T> =
  | { readonly ok: true; readonly data: T; readonly warnings: readonly DataWarning[] }
  | { readonly ok: false; readonly code: DataRefusalCode; readonly detail: string };

function refuse(
  code: DataRefusalCode,
  detail: string
): { ok: false; code: DataRefusalCode; detail: string } {
  return { ok: false, code, detail };
}

/** A name a template path can use: one valid segment, and not a forbidden one. */
function isFieldName(name: unknown): name is string {
  if (typeof name !== 'string') return false;
  const parsed = parseTemplateDataPath(name);
  return parsed.ok && !parsed.path.root && parsed.path.segments.length === 1;
}

function isRecord(value: unknown): value is object {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** An own data property, or undefined. Never runs a getter, never reads an inherited key. */
function ownValue(record: object, key: string): unknown {
  if (FORBIDDEN_NAMES.has(key)) return undefined;
  const descriptor = Object.getOwnPropertyDescriptor(record, key);
  return descriptor && 'value' in descriptor ? descriptor.value : undefined;
}

function newRecord(): DataRecord {
  return Object.create(null) as DataRecord;
}

/** A new record with the own enumerable data properties of `row`, minus forbidden names. */
function copyRecord(row: object): DataRecord {
  const copy = newRecord();
  for (const key of Object.keys(row)) {
    if (FORBIDDEN_NAMES.has(key)) continue;
    const descriptor = Object.getOwnPropertyDescriptor(row, key);
    if (descriptor && 'value' in descriptor) copy[key] = descriptor.value;
  }
  return copy;
}

/** Checks a row list: an array of at most `MAX_DATA_ROWS` objects. */
function checkRows(rows: unknown, name: string): string | null {
  if (!Array.isArray(rows)) return `${name}-not-array`;
  if (rows.length > MAX_DATA_ROWS) return `${name}-over-${MAX_DATA_ROWS}`;
  for (let index = 0; index < rows.length; index += 1) {
    if (!isRecord(rows[index])) return `${name}[${index}]-not-object`;
  }
  return null;
}

/**
 * Round a sum to `decimals` places. `groupRows` totals and the `dx:sum` aggregate both use it,
 * so both give the same number.
 */
export function roundTo(value: number, decimals: number): number {
  const factor = 10 ** decimals;
  const rounded = Math.round(value * factor) / factor;
  // `Math.round(-0.4)` is -0; a sum shows as 0.
  return rounded === 0 ? 0 : rounded;
}

interface OpenGroup {
  readonly key: unknown;
  readonly record: DataRecord;
  readonly children: DataRecord[];
  readonly totals: DataRecord;
}

/**
 * Nest flat rows into group levels. A new group starts when the key of a level changes from
 * the previous row, as a group band does, so the caller sorts the rows by the group keys.
 *
 * Each group holds `key`, the fields of its first row, its child list (the next level, or
 * `items`), and `totals` with the row count and the rounded sums. The result holds the first
 * level list and the grand `totals`. A sum value that is not a finite number counts as 0 and
 * adds a `type-mismatch` warning for its field.
 */
export function groupRows(rows: unknown, options: GroupRowsOptions): DataResult<DataRecord> {
  const rowsProblem = checkRows(rows, 'rows');
  if (rowsProblem) {
    return refuse(rowsProblem.includes('-over-') ? 'limit-exceeded' : 'type-mismatch', rowsProblem);
  }
  const list = rows as readonly object[];

  const groups = Array.isArray(options.groups) ? options.groups : [];
  if (groups.length === 0) return refuse('invalid-path', 'no-group-level');
  if (groups.length > MAX_GROUP_LEVELS) {
    return refuse('limit-exceeded', `groups-over-${MAX_GROUP_LEVELS}`);
  }
  const sum = options.sum ?? [];
  const countName = options.count ?? 'count';
  const names = [
    ...groups.flatMap((level) => [level?.by, level?.as]),
    options.items,
    countName,
    ...sum,
  ];
  for (const name of names) {
    if (!isFieldName(name)) return refuse('invalid-path', `bad-name:${String(name).slice(0, 64)}`);
  }
  if (sum.includes(countName)) return refuse('invalid-path', `sum-shadows-count:${countName}`);
  // A group writes `key` and `totals` itself, so a list cannot take either name.
  for (const name of [...groups.map((level) => level.as), options.items]) {
    if (RESERVED_GROUP_NAMES.has(name)) return refuse('invalid-path', `reserved-name:${name}`);
  }
  const decimals = options.decimals ?? 2;
  if (!Number.isInteger(decimals) || decimals < 0 || decimals > MAX_SUM_DECIMALS) {
    return refuse('invalid-path', 'bad-decimals');
  }

  const allTotals: DataRecord[] = [];
  const newTotals = (): DataRecord => {
    const totals = newRecord();
    totals[countName] = 0;
    for (const field of sum) totals[field] = 0;
    allTotals.push(totals);
    return totals;
  };

  const root = newRecord();
  const rootTotals = newTotals();
  const topList: DataRecord[] = [];
  root[groups[0]!.as] = topList;
  root.totals = rootTotals;

  const mismatches = new Map<string, { rows: number; firstRow: number }>();
  const open: (OpenGroup | undefined)[] = new Array<OpenGroup | undefined>(groups.length);
  const values = new Array<number>(sum.length);

  for (let rowIndex = 0; rowIndex < list.length; rowIndex += 1) {
    const row = list[rowIndex]!;

    // The outermost level whose key changed closes it and every level inside it.
    let changed = groups.length;
    for (let level = 0; level < groups.length; level += 1) {
      const current = open[level];
      if (!current || !Object.is(current.key, ownValue(row, groups[level]!.by))) {
        changed = level;
        break;
      }
    }
    for (let level = changed; level < groups.length; level += 1) {
      const key = ownValue(row, groups[level]!.by);
      const record = copyRecord(row);
      const children: DataRecord[] = [];
      const totals = newTotals();
      record.key = key;
      record[level + 1 < groups.length ? groups[level + 1]!.as : options.items] = children;
      record.totals = totals;
      (level === 0 ? topList : open[level - 1]!.children).push(record);
      open[level] = { key, record, children, totals };
    }
    open[groups.length - 1]!.children.push(copyRecord(row));

    sum.forEach((field, index) => {
      const value = ownValue(row, field);
      if (typeof value === 'number' && Number.isFinite(value)) {
        values[index] = value;
        return;
      }
      values[index] = 0;
      const seen = mismatches.get(field);
      if (seen) seen.rows += 1;
      else mismatches.set(field, { rows: 1, firstRow: rowIndex });
    });
    const add = (totals: DataRecord) => {
      totals[countName] = (totals[countName] as number) + 1;
      sum.forEach((field, index) => {
        totals[field] = (totals[field] as number) + values[index]!;
      });
    };
    add(rootTotals);
    for (const group of open) add(group!.totals);
  }

  for (const totals of allTotals) {
    for (const field of sum) totals[field] = roundTo(totals[field] as number, decimals);
  }

  const warnings: DataWarning[] = [...mismatches].map(([field, seen]) =>
    Object.freeze({ code: 'type-mismatch', field, rows: seen.rows, firstRow: seen.firstRow })
  );
  return { ok: true, data: root, warnings };
}

/**
 * Put each child row under the parent rows whose `on` field has the same value, in child
 * order, in a list named `as`. A parent with no child row gets an empty list. Returns new
 * parent objects and keeps both inputs unchanged.
 */
export function attachRows(
  parents: unknown,
  children: unknown,
  options: AttachRowsOptions
): DataResult<DataRecord[]> {
  for (const [rows, name] of [
    [parents, 'parents'],
    [children, 'children'],
  ] as const) {
    const problem = checkRows(rows, name);
    if (problem) {
      return refuse(problem.includes('-over-') ? 'limit-exceeded' : 'type-mismatch', problem);
    }
  }
  if (!isFieldName(options.on))
    return refuse('invalid-path', `bad-name:${String(options.on).slice(0, 64)}`);
  if (!isFieldName(options.as))
    return refuse('invalid-path', `bad-name:${String(options.as).slice(0, 64)}`);

  // `Map` compares keys by SameValueZero, so `1` and `'1'` stay apart, as `===` keeps them.
  const byKey = new Map<unknown, DataRecord[]>();
  for (const child of children as readonly object[]) {
    const key = ownValue(child, options.on);
    // A child with no link value belongs to no parent.
    if (key === undefined) continue;
    const copy = copyRecord(child);
    const list = byKey.get(key);
    if (list) list.push(copy);
    else byKey.set(key, [copy]);
  }

  const data = (parents as readonly object[]).map((parent) => {
    const record = copyRecord(parent);
    // Each parent gets its own list, so a host that edits one list does not edit another.
    record[options.as] = [...(byKey.get(ownValue(parent, options.on)) ?? [])];
    return record;
  });
  return { ok: true, data, warnings: [] };
}
