// The field catalog of a report template (`report-field-catalog` requirements "Field catalog
// from a schema and sample data", "Schema type wins over the sample type", "Fields in scope",
// and "Untrusted sample data").
//
// The catalog lists every data path that the schema declares or that the sample data holds.
// Each entry has the full schema key (with `[]` after list segments), a type, the list scope
// that holds it, and where it came from. A designer offers the paths of one scope with
// `fieldsInScope`. The lane is pure and DOM-free, so a Node.js tool can list fields too.

import type { TemplateFieldFormat, TemplateFieldType, TemplateSchema } from './template-schema.ts';
import {
  walkSample,
  type SampleLimitProblem,
  type SampleValueType,
} from './template-sample-walk.ts';

/** The type of a catalog entry: a field type, a list, or an object that holds other paths. */
export type TemplateCatalogType = TemplateFieldType | 'list' | 'object';

/** Where a catalog entry came from. */
export type TemplateCatalogSource = 'schema' | 'sample' | 'both';

/**
 * A note on a catalog entry. `type-mismatch`: a sample value does not match the type of the
 * entry (the schema type, or the first sample type when the schema does not declare it).
 */
export interface TemplateCatalogNote {
  readonly code: 'type-mismatch';
  readonly expected: TemplateCatalogType;
  /** The first sample type that does not match. */
  readonly found: SampleValueType;
}

/** A limit stopped the walk over the sample data. */
export type TemplateCatalogProblem = SampleLimitProblem;

/** One data path of the catalog. */
export interface TemplateCatalogEntry {
  /** The full key, such as `dias[].vendas[].TOTAL`. A list's own key has no `[]`: `dias`. */
  readonly key: string;
  /** The last segment, such as `TOTAL`. */
  readonly name: string;
  readonly type: TemplateCatalogType;
  /** The schema format, when the schema declares the key. */
  readonly format?: TemplateFieldFormat;
  /** The list scope that holds the entry, such as `dias[].vendas[]`, or `''` outside every list. */
  readonly scope: string;
  /** The path relative to `scope`, such as `TOTAL` or `totals.count`. */
  readonly path: string;
  readonly source: TemplateCatalogSource;
  readonly notes: readonly TemplateCatalogNote[];
  /** The paths inside this entry: object members, or the paths of a list's elements. */
  readonly children: readonly TemplateCatalogEntry[];
}

export interface TemplateFieldCatalog {
  /** The top-level entries, schema entries first, then sample-only entries. */
  readonly roots: readonly TemplateCatalogEntry[];
  /** Every entry by key, with a parent before its children. */
  readonly entries: ReadonlyMap<string, TemplateCatalogEntry>;
  readonly problems: readonly TemplateCatalogProblem[];
}

/** One path that a marker at a scope can use. */
export interface TemplateScopedField {
  readonly entry: TemplateCatalogEntry;
  /** The path to write in the tag: relative, `$.`-prefixed from the root, or a root path. */
  readonly path: string;
}

interface Draft {
  key: string;
  parent: string;
  name: string;
  type: TemplateCatalogType | null;
  format?: TemplateFieldFormat;
  inSchema: boolean;
  inSample: boolean;
  sampleType: SampleValueType | null;
  sampleTypes: readonly SampleValueType[];
}

/** The list scope of a key: the key up to its last `[]`, or `''`. */
function scopeOfKey(key: string): string {
  const end = key.lastIndexOf('[]');
  return end < 0 ? '' : key.slice(0, end + 2);
}

/** True when a sample value of type `found` can fill an entry of type `expected`. */
function matches(expected: TemplateCatalogType, found: SampleValueType): boolean {
  if (expected === found) return true;
  if (expected === 'currency') return found === 'number';
  // A text field shows any scalar as text.
  if (expected === 'text') return found === 'number' || found === 'date' || found === 'boolean';
  return false;
}

function draftFor(drafts: Map<string, Draft>, key: string, parent: string, name: string): Draft {
  let draft = drafts.get(key);
  if (!draft) {
    draft = {
      key,
      parent,
      name,
      type: null,
      inSchema: false,
      inSample: false,
      sampleType: null,
      sampleTypes: [],
    };
    drafts.set(key, draft);
  }
  return draft;
}

function addSchema(drafts: Map<string, Draft>, schema: TemplateSchema): void {
  for (const field of schema.fields.values()) {
    let prefix = '';
    let parent = '';
    field.segments.forEach((segment, index) => {
      const key = `${prefix}${segment.name}`;
      const draft = draftFor(drafts, key, parent, segment.name);
      draft.inSchema = true;
      if (index === field.segments.length - 1) {
        draft.type = field.format.type;
        draft.format = field.format;
      } else if (draft.type === null) {
        draft.type = segment.list ? 'list' : 'object';
      }
      prefix = `${key}${segment.list ? '[]' : ''}.`;
      parent = key;
    });
  }
}

/** A sample-only entry takes its first sample type, so a later value can mismatch it too. */
function noteFor(draft: Draft, type: TemplateCatalogType): TemplateCatalogNote | null {
  const found = draft.sampleTypes.find((sampleType) => !matches(type, sampleType));
  return found === undefined ? null : { code: 'type-mismatch', expected: type, found };
}

/**
 * Build the field catalog from a template schema, sample data, or both. The schema type and
 * format win over the sample type; a sample value that does not match carries a
 * `type-mismatch` note. The sample data is read within the limits of `walkSample`.
 */
export function fieldCatalog(
  schema?: TemplateSchema | null,
  sample?: unknown
): TemplateFieldCatalog {
  const drafts = new Map<string, Draft>();
  if (schema) addSchema(drafts, schema);

  const walk = walkSample(sample);
  for (const path of walk.paths.values()) {
    const draft = draftFor(drafts, path.key, path.parent, path.name);
    draft.inSample = true;
    draft.sampleType = path.type;
    draft.sampleTypes = path.types;
  }

  // Build bottom-up: each entry freezes after its children. Children follow their parent in
  // insertion order, so a reverse pass sees every child first.
  const childrenOf = new Map<string, TemplateCatalogEntry[]>();
  const built = new Map<string, TemplateCatalogEntry>();
  const ordered = [...drafts.values()];
  for (let index = ordered.length - 1; index >= 0; index -= 1) {
    const draft = ordered[index]!;
    const type: TemplateCatalogType = draft.type ?? draft.sampleType ?? 'text';
    const note = noteFor(draft, type);
    const scope = scopeOfKey(draft.key);
    const children = (childrenOf.get(draft.key) ?? []).reverse();
    const entry: TemplateCatalogEntry = Object.freeze({
      key: draft.key,
      name: draft.name,
      type,
      ...(draft.format ? { format: draft.format } : {}),
      scope,
      path: scope === '' ? draft.key : draft.key.slice(scope.length + 1),
      source: draft.inSchema ? (draft.inSample ? 'both' : 'schema') : 'sample',
      notes: Object.freeze(note ? [Object.freeze(note)] : []),
      children: Object.freeze(children),
    });
    built.set(draft.key, entry);
    const siblings = childrenOf.get(draft.parent);
    if (siblings) siblings.push(entry);
    else childrenOf.set(draft.parent, [entry]);
  }

  const entries = new Map<string, TemplateCatalogEntry>();
  for (const draft of ordered) entries.set(draft.key, built.get(draft.key)!);
  return {
    roots: Object.freeze((childrenOf.get('') ?? []).reverse()),
    entries,
    problems: walk.problems,
  };
}

/**
 * The paths that a marker at a list scope can use. `scope` is the joined list path with `[]`,
 * such as `dias[].vendas[]`, or `''` outside every list. Paths of the current element are
 * relative. Paths outside every list carry the `$.` prefix inside a list. Paths of an outer
 * list element, and paths inside a list of the scope, are not offered.
 */
export function fieldsInScope(
  catalog: TemplateFieldCatalog,
  scope: string
): readonly TemplateScopedField[] {
  const own: TemplateScopedField[] = [];
  const root: TemplateScopedField[] = [];
  for (const entry of catalog.entries.values()) {
    if (entry.scope === scope) own.push(Object.freeze({ entry, path: entry.path }));
    else if (entry.scope === '') root.push(Object.freeze({ entry, path: `$.${entry.path}` }));
  }
  return Object.freeze(scope === '' ? own : [...own, ...root]);
}
