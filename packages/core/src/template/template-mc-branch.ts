// The live copy of an `mc:AlternateContent` for the template walks (`report-template-model`,
// requirement "One copy of a text box gives markers"; `report-designer-textbox-fields` D1).
//
// A text box that Word writes holds its story twice: the DrawingML copy in `mc:Choice` and the
// VML copy in `mc:Fallback`. The marker walk and the fill walk read only the branch that the
// layout selects, so each marker counts and fills once. Save copies the live story over the
// fallback (`textboxFallbackExportPackageSteps`).

import {
  emptyNamespaceScope,
  isMcAlternateContent,
  namespaceScopeForNode,
  selectedRunLevelMcBranch,
} from '../store/package/drawing-projection.ts';
import type { OoxmlNode } from '../store/package/ooxml-tree.ts';

/** Prefix to namespace URI bindings in effect at a node. */
export type TemplateNamespaceScope = ReadonlyMap<string, string>;

/** The scope above the root of a part. */
export function rootTemplateNamespaceScope(): TemplateNamespaceScope {
  return emptyNamespaceScope();
}

/** The scope in effect inside `node`: `inherited` with the bindings that `node` declares. */
export function templateNamespaceScopeOf(
  inherited: TemplateNamespaceScope,
  node: OoxmlNode
): TemplateNamespaceScope {
  return node.kind === 'textValue' ? inherited : namespaceScopeForNode(inherited, node);
}

/**
 * For an `mc:AlternateContent`, the branch element that the layout reads: the first
 * `mc:Choice` whose requirements the engine supports, else the `mc:Fallback`. `null` when the
 * node is an `mc:AlternateContent` without a live branch. `undefined` when the node is not an
 * `mc:AlternateContent`. `scope` is the scope in effect inside the node.
 */
export function liveMcBranchOf(
  node: OoxmlNode,
  scope: TemplateNamespaceScope
): OoxmlNode | null | undefined {
  if (!isMcAlternateContent(node)) return undefined;
  return selectedRunLevelMcBranch(node, scope).branch;
}

/** Scope keys of scope objects, so a cache can tell scopes apart without comparing maps. */
const scopeKeys = new WeakMap<TemplateNamespaceScope, number>();
const scopeKeyByText = new Map<string, number>();
/** The most distinct scopes kept. Past it the table starts again with new keys. */
const MAX_SCOPE_KEYS = 1024;
let nextScopeKey = 0;

/**
 * A number that is equal for two scopes with the same bindings in the same order. A key is
 * never given to a second set of bindings, also after the table starts again.
 */
export function templateNamespaceScopeKey(scope: TemplateNamespaceScope): number {
  const cached = scopeKeys.get(scope);
  if (cached !== undefined) return cached;
  let text = '';
  for (const [prefix, uri] of scope) text += `${prefix}\u0000${uri}\u0001`;
  let key = scopeKeyByText.get(text);
  if (key === undefined) {
    if (scopeKeyByText.size >= MAX_SCOPE_KEYS) scopeKeyByText.clear();
    key = nextScopeKey;
    nextScopeKey += 1;
    scopeKeyByText.set(text, key);
  }
  scopeKeys.set(scope, key);
  return key;
}
