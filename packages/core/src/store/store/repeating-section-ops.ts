// Repeating section ops (`template-report-generation` §1).
//
// A `w15:repeatingSection` control holds one `w15:repeatingSectionItem` control per item. An
// item holds blocks (block level) or one or more table rows (row level), so the clone routine
// copies the item control as a whole, never one row of it.
//
// `expandRepeatingSection` is internal: report fill uses it to repeat a list prototype once for
// each data element in one op, with one identity allocator pass.

import { createNodeIdAllocator, replaceNode } from '../package/ooxml-edit.ts';
import type { EditOptions } from '../package/ooxml-edit.ts';
import type { OoxmlContentControlNode, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import {
  contentControlContentNodeOf,
  contentControlPropertiesOf,
  lockForbidsRemoval,
  repeatingSectionItemsOf,
} from '../package/content-control-nodes.ts';
import { createCloneIdentityAllocator, type CloneIdentityAllocator } from './clone-identities.ts';
import { itemCloneRefusal } from './repeating-section-safety.ts';
import { withParagraphDiff } from './content-control-value-content.ts';
import { replaceControlContent } from './tree-op-apply.ts';
import {
  contentControlAncestorsOf,
  effectiveLockOf,
  findContentControl,
  fromEdit,
  isBoundContentControl,
  parentOf,
  TEXT_DEPS,
} from './tree-op-nodes.ts';
import type { TreeDocOp, TreeOpRejection, TreeOpResult } from './tree-op-types.ts';

type AddRepeatingSectionItemOp = Extract<TreeDocOp, { op: 'addRepeatingSectionItem' }>;
type RemoveRepeatingSectionItemOp = Extract<TreeDocOp, { op: 'removeRepeatingSectionItem' }>;

/**
 * Make a repeating section hold exactly `count` items, all copies of its first item.
 *
 * The first item is the prototype and stays as it is. Every other item is removed, and
 * `count - 1` clones of the prototype follow it. Clones get fresh identities and no bookmarks
 * (see `clone-identities.ts`).
 *
 * A rich text control repeats its whole content instead (the plain list form of report
 * templates): the content is the prototype, and `count - 1` clones of it follow it.
 *
 * @internal Report fill only. No editor command issues it.
 */
export interface ExpandRepeatingSectionOp {
  readonly op: 'expandRepeatingSection';
  readonly controlId: string;
  /** The item count after the op: an integer from 1 to {@link MAX_REPEATING_SECTION_ITEMS}. */
  readonly count: number;
}

/** The most items one op can produce. Matches the report fill element limit. */
export const MAX_REPEATING_SECTION_ITEMS = 10_000;

/**
 * Copies `prototype` `copies` times. Each copy is one cloned item control, so a row-level item
 * of three rows clones as three rows. Returns `null` when the id space runs out.
 */
export function cloneRepeatingSectionItem(
  allocator: CloneIdentityAllocator,
  prototype: OoxmlContentControlNode,
  copies: number
): readonly OoxmlNode[] | null {
  const clones: OoxmlNode[] = [];
  for (let copy = 0; copy < copies; copy += 1) {
    const cloned = allocator.clone([prototype]);
    if (!cloned) return null;
    for (const node of cloned) clones.push(node);
  }
  return clones;
}

/** The repeating section `controlId` names, or the rejection that refuses an op on it. */
function sectionFor(
  part: OoxmlPart,
  controlId: unknown,
  contentForm = false
): { readonly section: OoxmlContentControlNode } | { readonly rejection: TreeOpRejection } {
  if (typeof controlId !== 'string' || controlId.length === 0) {
    return { rejection: 'unknown-control' };
  }
  const control = findContentControl(part, controlId);
  if (!control || control.kind !== 'contentControl') return { rejection: 'unknown-control' };
  const type = contentControlPropertiesOf(control).type;
  const repeats =
    type === 'repeatingSection' || (contentForm && (type === 'richText' || type === 'untyped'));
  if (!repeats) return { rejection: 'typeMismatch' };
  if (
    isBoundContentControl(control) ||
    contentControlAncestorsOf(part, control.id).some(isBoundContentControl)
  ) {
    return { rejection: 'bound' };
  }
  if (effectiveLockOf(part, control).content) return { rejection: 'locked' };
  return { section: control };
}

function isContentForm(control: OoxmlContentControlNode): boolean {
  return contentControlPropertiesOf(control).type !== 'repeatingSection';
}

export function validateExpandRepeatingSection(
  part: OoxmlPart,
  op: ExpandRepeatingSectionOp
): TreeOpRejection | null {
  const found = sectionFor(part, op.controlId, true);
  if ('rejection' in found) return found.rejection;
  if (!Number.isInteger(op.count) || op.count < 1 || op.count > MAX_REPEATING_SECTION_ITEMS) {
    return 'invalidArgs';
  }
  if (isContentForm(found.section)) {
    if (!contentControlContentNodeOf(found.section)?.children.length) return 'invalidArgs';
    return op.count > 1 ? itemCloneRefusal(part, found.section) : null;
  }
  const prototype = repeatingSectionItemsOf(found.section)[0];
  if (!prototype) return 'invalidArgs';
  if (op.count > 1) return itemCloneRefusal(part, prototype);
  return null;
}

/** Rebuilds the section with `content` and reports the effect, as a building block pick does. */
function withSectionContent(
  part: OoxmlPart,
  section: OoxmlContentControlNode,
  content: readonly OoxmlNode[],
  nextId: () => string,
  options?: EditOptions
): TreeOpResult {
  const owner = parentOf(part, section.id);
  const nextSection = replaceControlContent(section, content, nextId);
  const effect = withParagraphDiff(
    {
      dirty: owner ? [owner.id] : [section.id],
      created: [],
      deleted: [],
      dependencyKeys: TEXT_DEPS,
      impact: 'flow-structural',
    },
    section,
    nextSection
  );
  return fromEdit(replaceNode(part, section.id, nextSection, options), effect);
}

export function applyExpandRepeatingSection(
  part: OoxmlPart,
  op: ExpandRepeatingSectionOp,
  options?: EditOptions
): TreeOpResult {
  const rejection = validateExpandRepeatingSection(part, op);
  if (rejection) return { ok: false, reason: rejection };
  const section = findContentControl(part, op.controlId) as OoxmlContentControlNode;
  const content = contentControlContentNodeOf(section);
  if (!content) return { ok: false, reason: 'tree-invariant' };

  const nextId = createNodeIdAllocator(part, 'paste');
  if (isContentForm(section)) {
    const allocator = createCloneIdentityAllocator(part, nextId);
    const next: OoxmlNode[] = [...content.children];
    for (let copy = 1; copy < op.count; copy += 1) {
      const cloned = allocator.clone(content.children);
      if (!cloned) return { ok: false, reason: 'fragment-resource-budget' };
      for (const node of cloned) next.push(node);
    }
    return withSectionContent(part, section, next, nextId, options);
  }
  const prototype = repeatingSectionItemsOf(section)[0]!;
  const clones = cloneRepeatingSectionItem(
    createCloneIdentityAllocator(part, nextId),
    prototype,
    op.count - 1
  );
  if (!clones) return { ok: false, reason: 'fragment-resource-budget' };

  const items = new Set<OoxmlNode>(repeatingSectionItemsOf(section));
  const next: OoxmlNode[] = [];
  for (const child of content.children) {
    if (child === prototype) {
      next.push(child);
      for (const clone of clones) next.push(clone);
      continue;
    }
    if (!items.has(child)) next.push(child);
  }
  return withSectionContent(part, section, next, nextId, options);
}

const isIndex = (value: unknown): value is number =>
  typeof value === 'number' && Number.isInteger(value) && value >= 0;

/**
 * `addRepeatingSectionItem`: insert a copy of an item at `index` (0 to the item count), or
 * after the last item when `index` is absent. The copy comes from the item before `index`, or
 * from the first item when `index` is 0.
 */
export function validateAddRepeatingSectionItem(
  part: OoxmlPart,
  op: AddRepeatingSectionItemOp
): TreeOpRejection | null {
  const found = sectionFor(part, op.controlId);
  if ('rejection' in found) return found.rejection;
  const count = repeatingSectionItemsOf(found.section).length;
  if (count === 0) return 'invalidArgs';
  if (count >= MAX_REPEATING_SECTION_ITEMS) return 'invalidArgs';
  if (op.index !== undefined && (!isIndex(op.index) || op.index > count)) return 'invalidArgs';
  const items = repeatingSectionItemsOf(found.section);
  return itemCloneRefusal(part, items[Math.max((op.index ?? count) - 1, 0)]!);
}

export function applyAddRepeatingSectionItem(
  part: OoxmlPart,
  op: AddRepeatingSectionItemOp,
  options?: EditOptions
): TreeOpResult {
  const rejection = validateAddRepeatingSectionItem(part, op);
  if (rejection) return { ok: false, reason: rejection };
  const section = findContentControl(part, op.controlId) as OoxmlContentControlNode;
  const content = contentControlContentNodeOf(section);
  if (!content) return { ok: false, reason: 'tree-invariant' };
  const items = repeatingSectionItemsOf(section);
  const index = op.index ?? items.length;
  const source = items[Math.max(index - 1, 0)]!;
  // The copy lands after the item before `index`, or before the first item when `index` is 0.
  const anchor = index === 0 ? items[0]! : items[index - 1]!;

  const nextId = createNodeIdAllocator(part, 'paste');
  const clones = cloneRepeatingSectionItem(createCloneIdentityAllocator(part, nextId), source, 1);
  if (!clones) return { ok: false, reason: 'fragment-resource-budget' };

  const next: OoxmlNode[] = [];
  for (const child of content.children) {
    if (child === anchor && index === 0) for (const clone of clones) next.push(clone);
    next.push(child);
    if (child === anchor && index !== 0) for (const clone of clones) next.push(clone);
  }
  return withSectionContent(part, section, next, nextId, options);
}

/**
 * `removeRepeatingSectionItem`: remove the item at `index`.
 *
 * The last item stays: Word keeps at least one item in a section, and a section without an item
 * has no prototype left to add from. Removing it is `invalidArgs`.
 */
export function validateRemoveRepeatingSectionItem(
  part: OoxmlPart,
  op: RemoveRepeatingSectionItemOp
): TreeOpRejection | null {
  const found = sectionFor(part, op.controlId);
  if ('rejection' in found) return found.rejection;
  const items = repeatingSectionItemsOf(found.section);
  if (!isIndex(op.index) || op.index >= items.length) return 'invalidArgs';
  if (items.length === 1) return 'invalidArgs';
  if (lockForbidsRemoval(contentControlPropertiesOf(items[op.index]!).lock)) return 'locked';
  return null;
}

export function applyRemoveRepeatingSectionItem(
  part: OoxmlPart,
  op: RemoveRepeatingSectionItemOp,
  options?: EditOptions
): TreeOpResult {
  const rejection = validateRemoveRepeatingSectionItem(part, op);
  if (rejection) return { ok: false, reason: rejection };
  const section = findContentControl(part, op.controlId) as OoxmlContentControlNode;
  const content = contentControlContentNodeOf(section);
  if (!content) return { ok: false, reason: 'tree-invariant' };
  const removed = repeatingSectionItemsOf(section)[op.index]!;
  const next = content.children.filter((child) => child !== removed);
  return withSectionContent(part, section, next, createNodeIdAllocator(part), options);
}
