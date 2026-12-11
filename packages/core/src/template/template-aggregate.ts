// The schema side of aggregate markers (`report-template-aggregates`, design D4).
//
// An aggregate path such as `dias.vendas.TOTAL` names its lists without `[]`. The catalog of
// the schema says which segments are lists, so the schema key of the item field is
// `dias[].vendas[].TOTAL`. Validation and fill read the same key from this module, so a
// template that validates fills with the format that validation checked.

import {
  fieldCatalog,
  type TemplateCatalogType,
  type TemplateFieldCatalog,
} from './template-catalog.ts';
import type { TemplateSchema } from './template-schema.ts';
import type { TemplateDataPath } from './template-tag.ts';

/** Where an aggregate path leads in the schema catalog. */
export type TemplateAggregateKey =
  /** Every segment is a catalog entry. */
  | {
      readonly status: 'resolved';
      /** The catalog key of the last segment, such as `dias[].vendas[].TOTAL` or `vendas`. */
      readonly key: string;
      readonly type: TemplateCatalogType;
      /** True when a segment of the path is a list. */
      readonly reachesList: boolean;
    }
  /** A segment has no catalog entry. `key` is the path with the lists known so far. */
  | { readonly status: 'unknown'; readonly key: string };

/** The catalog of each schema object, built from the schema alone. */
const schemaCatalogs = new WeakMap<TemplateSchema, TemplateFieldCatalog>();

/** The field catalog of a schema, built one time for each schema object. */
export function schemaCatalog(schema: TemplateSchema): TemplateFieldCatalog {
  let catalog = schemaCatalogs.get(schema);
  if (!catalog) {
    catalog = fieldCatalog(schema);
    schemaCatalogs.set(schema, catalog);
  }
  return catalog;
}

/**
 * The catalog key of an aggregate path. `scope` is the list key of the enclosing list, such as
 * `dias[]`, or `''` outside every list. A `$.` path starts again at the root.
 */
export function templateAggregateKey(
  catalog: TemplateFieldCatalog,
  scope: string,
  path: TemplateDataPath
): TemplateAggregateKey {
  let base = path.root ? '' : scope;
  let key = '';
  let type: TemplateCatalogType = 'object';
  let reachesList = false;
  const { segments } = path;
  for (let index = 0; index < segments.length; index += 1) {
    key = base === '' ? segments[index]! : `${base}.${segments[index]!}`;
    const entry = catalog.entries.get(key);
    if (!entry) {
      const rest = segments.slice(index + 1);
      return { status: 'unknown', key: rest.length === 0 ? key : `${key}.${rest.join('.')}` };
    }
    type = entry.type;
    if (type === 'list') {
      reachesList = true;
      base = `${key}[]`;
    } else {
      base = key;
    }
  }
  return { status: 'resolved', key, type, reachesList };
}
