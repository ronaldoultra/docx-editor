// The identities in use in one part: `w14:paraId` values and content control `w:id` values.
//
// A clone of content must not reuse an identity that the part already holds, or Word reports
// the file as damaged. A scan of the whole part for each clone made a report fill quadratic:
// fill expands one list for each data element. So the part index (`ooxml-edit.ts`) keeps these
// sets, and each edit adds the identities of the nodes it introduces, at the cost of the edit.
//
// The sets are MONOTONE. An edit adds identities and never removes them, so the sets are a
// superset of the identities in the part. A superset is safe for allocation: it can only make
// the allocator skip a free value. This also keeps a removed identity out of reuse, as the
// node id mint does for collaboration.
//
// This module does not import `ooxml-edit.ts`, so that module can call it.

import { W14_NAMESPACE_URI, WML_NAMESPACE_URI } from './ooxml-shared.ts';
import type { OoxmlNode } from './ooxml-tree.ts';

const PARA_ID_PATTERN = /^[0-9A-Fa-f]{8}$/;
const DECIMAL_ID_PATTERN = /^-?\d{1,10}$/;

/** Valid per MS-DOCX: 8 hex digits, non-zero, below 0x80000000. */
export function isValidParaId(value: string): boolean {
  if (!PARA_ID_PATTERN.test(value)) return false;
  const numeric = Number.parseInt(value, 16);
  return numeric !== 0 && numeric < 0x80000000;
}

/** The authored `w14:paraId` value of an element, verbatim, or null. */
export function paraIdOf(node: OoxmlNode): string | null {
  if (node.kind === 'textValue') return null;
  for (const attribute of node.attributes) {
    if (attribute.namespaceUri === W14_NAMESPACE_URI && attribute.localName === 'paraId')
      return attribute.value;
  }
  return null;
}

/** The identities in use in one part, kept on its index. */
export interface PartIdentities {
  /** Valid `w14:paraId` values, upper case. */
  readonly paraIds: Set<string>;
  /** Content control `w:id` values, as written and, for a decimal value, normalized. */
  readonly controlIds: Set<string>;
  /**
   * The next dense control id to try. Monotone, so each allocation resumes where the last
   * one stopped instead of probing every id in use from 1.
   */
  nextControlId: number;
}

/**
 * Add the identities that `node` itself carries, not those of its children.
 *
 * Every `w:id` element counts as a control id. In WordprocessingML only `w:sdtPr` holds a
 * `w:id` element, and a value from another place only makes the set larger, which is safe.
 */
export function recordOwnIdentities(identities: PartIdentities, node: OoxmlNode): void {
  if (node.kind === 'textValue') return;
  const paraId = paraIdOf(node);
  if (paraId !== null && isValidParaId(paraId)) identities.paraIds.add(paraId.toUpperCase());
  if (node.localName !== 'id' || node.namespaceUri !== WML_NAMESPACE_URI) return;
  for (const attribute of node.attributes) {
    if (attribute.localName !== 'val' || attribute.namespaceUri !== WML_NAMESPACE_URI) continue;
    identities.controlIds.add(attribute.value);
    if (DECIMAL_ID_PATTERN.test(attribute.value))
      identities.controlIds.add(String(Number(attribute.value)));
  }
}

/** Add the identities of `roots` and every node under them. Iterative, for deep files. */
export function recordSubtreeIdentities(
  identities: PartIdentities,
  roots: readonly OoxmlNode[]
): void {
  const stack = [...roots];
  for (let node = stack.pop(); node; node = stack.pop()) {
    if (node.kind === 'textValue') continue;
    recordOwnIdentities(identities, node);
    for (const child of node.children) stack.push(child);
  }
}

/** The identities of `roots`, read once. */
export function scanPartIdentities(roots: readonly OoxmlNode[]): PartIdentities {
  const identities: PartIdentities = {
    paraIds: new Set(),
    controlIds: new Set(),
    nextControlId: 1,
  };
  recordSubtreeIdentities(identities, roots);
  return identities;
}
