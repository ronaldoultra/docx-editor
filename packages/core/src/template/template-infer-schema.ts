// Infer a first template schema from sample data (`report-field-catalog` requirement "Infer a
// schema from sample data").
//
// The output is the JSON form that `readTemplateSchema` reads, so a host can save it beside
// the template. A finite number is `number`, an ISO 8601 date string is `date` with the
// pattern `dd/MM/yyyy`, a boolean is `boolean`, an image object is `image`, and any other
// scalar is `text`. The type of a path comes from its first value that gives one. Lists and
// objects declare no field of their own: their members do.

import { parseSchemaKey } from './template-schema.ts';
import { walkSample, type SampleLimitProblem } from './template-sample-walk.ts';

/** The date pattern of an inferred `date` field. */
export const INFERRED_DATE_PATTERN = 'dd/MM/yyyy';

/** One field definition of an inferred schema. */
export type InferredFieldDefinition =
  | { readonly type: 'text' }
  | { readonly type: 'number' }
  | { readonly type: 'date'; readonly pattern: typeof INFERRED_DATE_PATTERN }
  | { readonly type: 'boolean' }
  | { readonly type: 'image' };

/** An inferred schema, in the JSON form of a template schema. */
export interface InferredTemplateSchema {
  readonly version: 1;
  readonly fields: Readonly<Record<string, InferredFieldDefinition>>;
}

export interface TemplateSchemaInference {
  readonly schema: InferredTemplateSchema;
  /** A `limit-exceeded` problem for each limit that stopped the walk. */
  readonly problems: readonly SampleLimitProblem[];
}

/** Infer a schema from sample data. A root that is not a plain object gives no fields. */
export function inferSchema(sample: unknown): TemplateSchemaInference {
  const walk = walkSample(sample);
  const holders = new Set<string>();
  for (const path of walk.paths.values()) holders.add(path.parent);

  const fields: Record<string, InferredFieldDefinition> = {};
  for (const path of walk.paths.values()) {
    if (path.type === 'list' || path.type === 'object') continue;
    // A path with only null values and members of its own is an object.
    if (path.type === null && holders.has(path.key)) continue;
    if (!parseSchemaKey(path.key).ok) continue;
    fields[path.key] = Object.freeze(definitionOf(path.type));
  }
  return {
    schema: Object.freeze({ version: 1, fields: Object.freeze(fields) }),
    problems: walk.problems,
  };
}

function definitionOf(
  type: 'text' | 'number' | 'date' | 'boolean' | 'image' | null
): InferredFieldDefinition {
  switch (type) {
    case 'number':
      return { type: 'number' };
    case 'date':
      return { type: 'date', pattern: INFERRED_DATE_PATTERN };
    case 'boolean':
      return { type: 'boolean' };
    case 'image':
      return { type: 'image' };
    default:
      return { type: 'text' };
  }
}
