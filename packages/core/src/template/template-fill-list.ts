// List reads for fill (`report-template-fill`, requirements "Lists repeat their prototype" and
// "Nested lists"; design D2 and D11).
//
// Fill expands a list with `expandRepeatingSection`, then fills each copy against its own
// element. These reads give the elements of a list value and the copies of an expanded list.

import {
  contentControlContentNodeOf,
  contentControlPropertiesOf,
  repeatingSectionItemsOf,
} from '../store/package/content-control-nodes.ts';
import type { OoxmlNode } from '../store/package/ooxml-tree.ts';

/** The most elements a list can fill. */
export const MAX_FILL_LIST_ELEMENTS = 10_000;

/** The elements of a list value. */
export type FillListElements =
  | { readonly ok: true; readonly elements: readonly unknown[] }
  | {
      readonly ok: false;
      readonly code: 'type-mismatch' | 'limit-exceeded';
      readonly detail: string;
    };

/**
 * Read the elements of a list value. A missing value or `null` is an empty list. Each element
 * is an own data property of the array, so a getter never runs and a hole is `undefined`.
 */
export function fillListElements(value: unknown, limit = MAX_FILL_LIST_ELEMENTS): FillListElements {
  if (value === undefined || value === null) return { ok: true, elements: [] };
  if (!Array.isArray(value)) return { ok: false, code: 'type-mismatch', detail: 'list-not-array' };
  if (value.length > limit) {
    return { ok: false, code: 'limit-exceeded', detail: `list-over-${limit}` };
  }
  const elements: unknown[] = [];
  for (let index = 0; index < value.length; index += 1) {
    const descriptor = Object.getOwnPropertyDescriptor(value, index);
    elements.push(descriptor && 'value' in descriptor ? descriptor.value : undefined);
  }
  return { ok: true, elements };
}

/** True when the list control is a `w15:repeatingSection`, not a rich text control. */
export function isRepeatingSectionList(control: OoxmlNode): boolean {
  return contentControlPropertiesOf(control).type === 'repeatingSection';
}

/** The prototype nodes of a list: the first item of a repeating section, or the content. */
export function listPrototypeNodes(control: OoxmlNode): readonly OoxmlNode[] {
  if (isRepeatingSectionList(control)) return repeatingSectionItemsOf(control).slice(0, 1);
  return contentControlContentNodeOf(control)?.children ?? [];
}

/** The number of content nodes of a rich text list control: the size of its prototype. */
export function listPrototypeLength(control: OoxmlNode): number {
  return contentControlContentNodeOf(control)?.children.length ?? 0;
}

/**
 * The copies of an expanded list, in order: the nodes each element fills. A repeating section
 * gives one item control per copy. A rich text list gives its prototype nodes, then `count - 1`
 * clones of equal size, because every clone comes from the same prototype.
 */
export function expandedListCopies(
  control: OoxmlNode,
  count: number,
  prototypeLength: number
): readonly (readonly OoxmlNode[])[] | null {
  if (isRepeatingSectionList(control)) {
    const items = repeatingSectionItemsOf(control);
    return items.length === count ? items.map((item) => [item]) : null;
  }
  const children = contentControlContentNodeOf(control)?.children ?? [];
  if (count === 1) return children.length === prototypeLength ? [children] : null;
  const cloned = children.length - prototypeLength;
  const size = cloned / (count - 1);
  if (cloned < 0 || !Number.isInteger(size)) return null;
  const copies: OoxmlNode[][] = [children.slice(0, prototypeLength)];
  for (let copy = 0; copy < count - 1; copy += 1) {
    const start = prototypeLength + copy * size;
    copies.push(children.slice(start, start + size));
  }
  return copies;
}
