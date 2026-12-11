// Fresh identities for cloned repeating section items (`template-report-generation` D5).
//
// A clone of an item must not share an identity with any node already in the package, or
// Word reports the file as damaged. The allocator reads the identities in use from the part
// index (`partIdentities`), which keeps them up to date edit by edit, so an op does not read
// the whole part again. Each clone then draws fresh values:
//
// - a fresh tree node id on every node, from the caller's node id allocator;
// - a fresh `w14:paraId` and `w14:textId` on every element that carries a `w14:paraId`
//   (paragraphs and table rows), and on every paragraph when the part root binds w14;
// - a fresh `w:id` in every content control's `w:sdtPr`.
//
// A bookmark in a clone is dropped, not renamed: Word requires unique bookmark names, and a
// report has no use for copies of one. `building-block-identities.ts` solves the same problem
// for building blocks; this module reuses its minting rules (actor stripes, `mintParaId`).

import {
  MAX_DECIMAL_ID,
  resolveAllocationActor,
  stripedDecimalIdSequence,
} from '../package/actor-scoped-ids.ts';
import { partIdentities } from '../package/ooxml-edit.ts';
import type { OoxmlAttribute, OoxmlElement, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { recordSubtreeIdentities } from '../package/part-identities.ts';
import {
  mintedParagraphIdentityAttributes,
  mintParaId,
  paraIdOf,
  w14RootPrefix,
} from '../package/para-id.ts';
import { W14_NAMESPACE_URI, WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';

/** Clones content with fresh identities. One allocator serves every clone of one op. */
export interface CloneIdentityAllocator {
  /**
   * Copies `nodes` with fresh identities and without bookmarks.
   *
   * Returns `null` when the id space is exhausted; the caller refuses the whole op.
   */
  clone(nodes: readonly OoxmlNode[]): readonly OoxmlNode[] | null;
}

function isWml(node: OoxmlElement, localName: string): boolean {
  return node.namespaceUri === WML_NAMESPACE_URI && node.localName === localName;
}

function isBookmarkBoundary(node: OoxmlElement): boolean {
  return isWml(node, 'bookmarkStart') || isWml(node, 'bookmarkEnd');
}

function isW14Identity(attribute: OoxmlAttribute): boolean {
  return (
    attribute.namespaceUri === W14_NAMESPACE_URI &&
    (attribute.localName === 'paraId' || attribute.localName === 'textId')
  );
}

/** The `@w:val` of an `w:sdtPr/w:id`, or undefined for any other node. */
function controlIdValue(node: OoxmlElement, parent: OoxmlElement | undefined): string | undefined {
  if (!parent || !isWml(parent, 'sdtPr') || !isWml(node, 'id')) return undefined;
  return node.attributes.find(
    (attribute) => attribute.localName === 'val' && attribute.namespaceUri === WML_NAMESPACE_URI
  )?.value;
}

/**
 * Creates the allocator for one op on `part`.
 *
 * `otherRoots` are the roots of the other story parts (headers, footers) whose identities a
 * clone must not reuse either. `nextNodeId` is the part's node id allocator.
 */
export function createCloneIdentityAllocator(
  part: OoxmlPart,
  nextNodeId: () => string,
  otherRoots: readonly OoxmlNode[] = []
): CloneIdentityAllocator {
  const identities = partIdentities(part);
  // Other parts' identities join this part's sets. A larger set is safe (`part-identities.ts`).
  if (otherRoots.length > 0) recordSubtreeIdentities(identities, otherRoots);
  const { paraIds, controlIds } = identities;
  const w14Prefix = w14RootPrefix(part.root);

  const actor = resolveAllocationActor();
  const stripedControlIds = actor
    ? stripedDecimalIdSequence(controlIds, actor, MAX_DECIMAL_ID)
    : null;
  let exhausted = false;

  const mintControlId = (): string => {
    if (stripedControlIds) {
      const id = stripedControlIds();
      if (id === null) {
        exhausted = true;
        return '0';
      }
      controlIds.add(id);
      return id;
    }
    // The frontier lives on the part index, so the next op resumes here.
    while (
      identities.nextControlId <= MAX_DECIMAL_ID &&
      controlIds.has(String(identities.nextControlId))
    ) {
      identities.nextControlId += 1;
    }
    if (identities.nextControlId > MAX_DECIMAL_ID) {
      exhausted = true;
      return '0';
    }
    const id = String(identities.nextControlId);
    identities.nextControlId += 1;
    controlIds.add(id);
    return id;
  };

  const mintParagraphIdentity = (seed: string): readonly OoxmlAttribute[] => {
    const paraId = mintParaId(seed, paraIds);
    paraIds.add(paraId);
    return mintedParagraphIdentityAttributes(w14Prefix ?? 'w14', paraId);
  };

  const rewrite = (node: OoxmlNode, parent: OoxmlElement | undefined): OoxmlNode | null => {
    if (node.kind === 'textValue')
      return { id: nextNodeId(), kind: 'textValue', value: node.value };
    if (isBookmarkBoundary(node)) return null;
    const id = nextNodeId();
    let attributes = node.attributes;
    if (controlIdValue(node, parent) !== undefined) {
      const fresh = mintControlId();
      attributes = attributes.map((attribute) =>
        attribute.localName === 'val' && attribute.namespaceUri === WML_NAMESPACE_URI
          ? { ...attribute, value: fresh }
          : attribute
      );
    }
    const carriesParaId = paraIdOf(node) !== null;
    if (carriesParaId || (w14Prefix !== null && isWml(node, 'p'))) {
      attributes = [
        ...attributes.filter((attribute) => !isW14Identity(attribute)),
        ...mintParagraphIdentity(id),
      ];
    }
    const children: OoxmlNode[] = [];
    for (const child of node.children) {
      const copy = rewrite(child, node);
      if (copy) children.push(copy);
    }
    return { ...node, id, attributes, children } as OoxmlNode;
  };

  return {
    clone(nodes) {
      const copies: OoxmlNode[] = [];
      for (const node of nodes) {
        const copy = rewrite(node, undefined);
        if (copy) copies.push(copy);
      }
      return exhausted ? null : copies;
    },
  };
}
