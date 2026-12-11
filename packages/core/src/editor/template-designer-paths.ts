// Catalog keys to written marker paths (`report-template-designer` §3.3, design D3).
//
// A designer names a data path by its catalog key: the full key with `[]` after each list
// segment, such as `dias[].vendas[].TOTAL`, or a root path with `$.`, such as `$.company`. A
// marker in a template holds the path RELATIVE to the innermost list that holds it, as the fill
// lookup reads it, or a `$.` path for a root path inside a list. This module turns one into the
// other for the list scope at the caret, and refuses a key that the scope cannot reach.

/** Why a designer action was refused before it reached the editor. */
export type TemplateDesignerRefusalCode =
  | 'no-document'
  | 'invalid-path'
  | 'out-of-scope'
  | 'invalid-level'
  | 'not-a-list'
  | 'not-an-image'
  | 'unknown-marker'
  | 'not-collapsed'
  | 'no-table-here'
  | 'aggregate-without-list'
  | 'aggregate-type'
  | 'invalid-comparison'
  | 'not-in-header-footer';

export type WrittenPath =
  | {
      readonly ok: true;
      /** The path to write in the tag, relative to the scope or with `$.`. */
      readonly path: string;
      /** True when the key names a list (it ends with `[]`). */
      readonly list: boolean;
    }
  | { readonly ok: false; readonly code: TemplateDesignerRefusalCode; readonly reason: string };

const LIST_MARK = '[]';

function refused(code: TemplateDesignerRefusalCode, reason: string): WrittenPath {
  return { ok: false, code, reason };
}

/**
 * The path a marker at `scope` writes for a catalog key. `isValidPath` is the data path
 * grammar of the template lane, passed in so this module loads no lane code.
 */
export function writtenPathAt(
  key: string,
  scope: string,
  isValidPath: (path: string) => boolean
): WrittenPath {
  let rest = key;
  let fromRoot = false;
  if (rest.startsWith('$.')) {
    rest = rest.slice(2);
    fromRoot = true;
  }
  const list = rest.endsWith(LIST_MARK);
  if (list) rest = rest.slice(0, -LIST_MARK.length);
  // The list scope of the key: everything up to its last `[]`.
  const cut = rest.lastIndexOf(LIST_MARK);
  const keyScope = cut < 0 ? '' : rest.slice(0, cut + LIST_MARK.length);
  const relative = cut < 0 ? rest : rest.slice(cut + LIST_MARK.length + 1);
  if (fromRoot && keyScope !== '') {
    return refused('invalid-path', 'a root path cannot name a list element');
  }
  if (cut >= 0 && rest.charAt(cut + LIST_MARK.length) !== '.') {
    return refused('invalid-path', 'a list key continues with "." after "[]"');
  }

  let path: string;
  if (keyScope === scope) path = relative;
  else if (keyScope === '') path = scope === '' ? relative : `$.${relative}`;
  else return refused('out-of-scope', `"${key}" is not in the list scope "${scope}"`);

  if (!isValidPath(path)) return refused('invalid-path', `"${key}" is not a valid data path`);
  return { ok: true, path, list };
}

/**
 * The path an aggregate marker at `scope` writes for a catalog key (design D4). An aggregate
 * reads through lists, so its path names them without `[]`: the key `dias[].vendas[].TOTAL`
 * at the scope `dias[]` writes `vendas.TOTAL`. A key outside the scope starts again at the
 * root with `$.`. `isList` reads the catalog: the key `vendas` of a list reaches that list.
 */
export function aggregatePathAt(
  key: string,
  scope: string,
  isValidPath: (path: string) => boolean,
  isList: (key: string) => boolean
): WrittenPath {
  let rest = key;
  let fromRoot = false;
  if (rest.startsWith('$.')) {
    rest = rest.slice(2);
    fromRoot = true;
  }
  let reachesList = rest.endsWith(LIST_MARK);
  if (reachesList) rest = rest.slice(0, -LIST_MARK.length);
  if (isList(rest)) reachesList = true;

  let relative: string;
  let prefix = '';
  if (scope === '') relative = rest;
  else if (!fromRoot && rest.startsWith(`${scope}.`)) relative = rest.slice(scope.length + 1);
  else {
    relative = rest;
    prefix = '$.';
  }
  if (relative.includes(LIST_MARK)) reachesList = true;
  if (!reachesList) {
    return refused('aggregate-without-list', `"${key}" reaches no list from "${scope}"`);
  }
  const path = prefix + relative.replaceAll(LIST_MARK, '');
  if (!isValidPath(path)) return refused('invalid-path', `"${key}" is not a valid data path`);
  return { ok: true, path, list: false };
}
