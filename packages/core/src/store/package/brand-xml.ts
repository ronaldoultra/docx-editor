// Shared tree helpers of the client brand package write (`brand-theme.ts`, `brand-styles.ts`,
// `brand-furniture.ts`).
//
// Every node the brand adds is engine markup with escaped values, parsed in the context of
// the part that receives it, so the canonical builder gives it the same typed kinds a file
// read gives. The parsed nodes then take ids from the receiving part.
import { readOoxmlPart, type OoxmlElement, type OoxmlNode, type OoxmlPart } from './ooxml-tree.ts';
import { createNodeIdAllocator } from './ooxml-edit.ts';
import { withFreshIds } from './hf-lifecycle-shell.ts';

/** The element children of a node, without text values. */
export function elementChildren(node: OoxmlNode): readonly OoxmlElement[] {
  if (node.kind === 'textValue') return [];
  // A union of element kinds has a union of child array types, which loses the predicate.
  const children: readonly OoxmlNode[] = node.children;
  return children.filter((child): child is OoxmlElement => child.kind !== 'textValue');
}

/** The first element child with this name, or null. */
export function childNamed(
  node: OoxmlNode,
  namespaceUri: string,
  localName: string
): OoxmlElement | null {
  return (
    elementChildren(node).find(
      (child) => child.namespaceUri === namespaceUri && child.localName === localName
    ) ?? null
  );
}

/** The value of the first attribute with this local name (any namespace), or undefined. */
export function attributeValue(node: OoxmlElement, localName: string): string | undefined {
  return node.attributes.find((attribute) => attribute.localName === localName)?.value;
}

/**
 * Parses `wrapperXml` in the context of `part`, picks one element of the result, and gives it
 * and its subtree fresh ids from `part`. The wrapper declares every namespace prefix the
 * picked element uses, and the picked element keeps those declarations, so it stays valid in
 * a part whose root binds other prefixes.
 */
export function parsedFragment(
  part: OoxmlPart,
  wrapperXml: string,
  pick: (root: OoxmlElement) => OoxmlElement | null
): OoxmlElement | null {
  const read = readOoxmlPart(wrapperXml, { name: part.name, contentType: part.contentType });
  if (!read.ok) return null;
  const picked = pick(read.part.root);
  if (!picked) return null;
  const nextId = createNodeIdAllocator(part);
  const fresh = withFreshIds(picked, nextId) as OoxmlElement;
  return { ...fresh, namespaceBindings: read.part.root.namespaceBindings } as OoxmlElement;
}

/**
 * Where a child named `localName` goes among `children` so that the schema sequence `order`
 * holds: after the last child whose name comes earlier in `order`. A child whose name is not
 * in `order` (an extension) does not move the index.
 */
export function sequenceIndex(
  children: readonly OoxmlNode[],
  localName: string,
  order: readonly string[]
): number {
  const rank = order.indexOf(localName);
  let index = 0;
  children.forEach((child, position) => {
    if (child.kind === 'textValue') return;
    const childRank = order.indexOf(child.localName);
    if (childRank !== -1 && childRank < rank) index = position + 1;
  });
  return index;
}
