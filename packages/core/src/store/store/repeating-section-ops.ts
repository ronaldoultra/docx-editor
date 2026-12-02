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
  repeatingSectionItemsOf,
} from '../package/content-control-nodes.ts';
import { createCloneIdentityAllocator, type CloneIdentityAllocator } from './clone-identities.ts';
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
import type { TreeOpRejection, TreeOpResult } from './tree-op-types.ts';

/**
 * Make a repeating section hold exactly `count` items, all copies of its first item.
 *
 * The first item is the prototype and stays as it is. Every other item is removed, and
 * `count - 1` clones of the prototype follow it. Clones get fresh identities and no bookmarks
 * (see `clone-identities.ts`).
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
  controlId: unknown
): { readonly section: OoxmlContentControlNode } | { readonly rejection: TreeOpRejection } {
  if (typeof controlId !== 'string' || controlId.length === 0) {
    return { rejection: 'unknown-control' };
  }
  const control = findContentControl(part, controlId);
  if (!control || control.kind !== 'contentControl') return { rejection: 'unknown-control' };
  if (contentControlPropertiesOf(control).type !== 'repeatingSection') {
    return { rejection: 'typeMismatch' };
  }
  if (
    isBoundContentControl(control) ||
    contentControlAncestorsOf(part, control.id).some(isBoundContentControl)
  ) {
    return { rejection: 'bound' };
  }
  if (effectiveLockOf(part, control).content) return { rejection: 'locked' };
  return { section: control };
}

export function validateExpandRepeatingSection(
  part: OoxmlPart,
  op: ExpandRepeatingSectionOp
): TreeOpRejection | null {
  const found = sectionFor(part, op.controlId);
  if ('rejection' in found) return found.rejection;
  if (!Number.isInteger(op.count) || op.count < 1 || op.count > MAX_REPEATING_SECTION_ITEMS) {
    return 'invalidArgs';
  }
  if (repeatingSectionItemsOf(found.section).length === 0) return 'invalidArgs';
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
  const prototype = repeatingSectionItemsOf(section)[0]!;
  if (!content) return { ok: false, reason: 'tree-invariant' };

  const nextId = createNodeIdAllocator(part, 'paste');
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
