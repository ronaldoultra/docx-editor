// The store ops of the content control commands that address an EXISTING control:
// `setContentControlValue`, `setContentControlProperties`, and `removeContentControl`
// (`report-template-designer` §3.5).
//
// A command names its control by a `DocTarget`, by the caret, or by a `ContentControlRef`: the
// id of the control node. The id names its own part, so a row-level control or a control in a
// header is addressed exactly, without the paragraph anchor of the body.

import type { DocTarget } from '../contracts/types.ts';
import type { ContentControlRef } from '../contracts/types.ts';
import {
  contentControlPropertiesOf,
  repeatingSectionItemsOf,
} from '../store/package/content-control-nodes.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import type { OoxmlNode } from '../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';

/** The commands that act on one existing control. */
export type TargetedContentControlCommand =
  | { type: 'setContentControlValue'; target?: DocTarget | ContentControlRef; value: string }
  | {
      type: 'setContentControlProperties';
      target?: DocTarget | ContentControlRef;
      tag?: string | null;
      title?: string | null;
      placeholder?: string;
    }
  | { type: 'removeContentControl'; target?: DocTarget | ContentControlRef };

export function isContentControlRef(
  target: DocTarget | ContentControlRef | undefined
): target is ContentControlRef {
  return (
    typeof target === 'object' &&
    target !== null &&
    'controlId' in target &&
    typeof target.controlId === 'string'
  );
}

/** The `DocTarget` of a command, for a refusal: a control ref is not one. */
export function docTargetOf(
  target: DocTarget | ContentControlRef | undefined
): DocTarget | undefined {
  return isContentControlRef(target) ? undefined : target;
}

export type ControlRefResolution =
  { ok: true; controlId: string } | { ok: false; code: 'notFound'; reason: string };

/** The control a `ContentControlRef` names, in whichever story holds it. */
export function resolveContentControlRef(
  surface: PaginatedSurface,
  ref: ContentControlRef
): ControlRefResolution {
  const part = partOfNodeId(surface.session, ref.controlId);
  const node = part ? findNode(part, ref.controlId) : null;
  if (!node || node.kind !== 'contentControl') {
    return {
      ok: false,
      code: 'notFound',
      reason: `no content control has the id '${ref.controlId}'`,
    };
  }
  return { ok: true, controlId: node.id };
}

/**
 * The ops of a command on the control `controlId`. A removal of a repeating section also
 * removes each of its items, in the same transaction, so their content stays and no item is
 * left without its section.
 */
export function targetedContentControlOps(
  surface: PaginatedSurface,
  command: TargetedContentControlCommand,
  controlId: string
): TreeDocOp[] {
  switch (command.type) {
    case 'setContentControlValue':
      return [{ op: 'setContentControlValue', controlId, value: command.value }];
    case 'setContentControlProperties': {
      const set: TreeDocOp = {
        op: 'setContentControlProperties',
        controlId,
        ...(command.tag === undefined ? {} : { tag: command.tag }),
        ...(command.title === undefined ? {} : { alias: command.title }),
        ...(command.placeholder === undefined ? {} : { placeholder: command.placeholder }),
      };
      // The control's own lock guards its content and its existence, not its properties, as in
      // Word. So it comes off for the change and goes back on, in the same transaction. A lock
      // of an enclosing control still refuses.
      const part = partOfNodeId(surface.session, controlId);
      const control = part ? findNode(part, controlId) : null;
      const lock = control ? contentControlPropertiesOf(control).lock : 'unlocked';
      if (lock === 'unlocked') return [set];
      return [
        { op: 'setContentControlProperties', controlId, lock: 'unlocked' },
        set,
        { op: 'setContentControlProperties', controlId, lock },
      ];
    }
    case 'removeContentControl': {
      const part = partOfNodeId(surface.session, controlId);
      const control: OoxmlNode | null = part ? findNode(part, controlId) : null;
      const items = control?.kind === 'contentControl' ? repeatingSectionItemsOf(control) : [];
      return [
        { op: 'removeContentControl', controlId },
        ...items.map((item): TreeDocOp => ({ op: 'removeContentControl', controlId: item.id })),
      ];
    }
  }
}
