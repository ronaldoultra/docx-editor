// `fillContentControlText` (`template-report-generation` task 3.2).
//
// Report fill writes a formatted value into a text control. `setContentControlValue` is the
// editor's write, and an empty value there brings back the placeholder prompt. A filled field
// must be empty instead, with `w:showingPlcHdr` cleared, so fill has its own internal op:
//
// - The value takes the run formatting of the first run of the control content, without the
//   placeholder style (the same face rule as `setContentControlValue`).
// - `\n` becomes `w:br` and `\t` becomes `w:tab`. A single-line plain text control writes a
//   space for `\n`, because Word refuses a break there.
// - An empty value leaves one empty run, so the paragraph keeps its formatting.
// - `w:showingPlcHdr` is cleared in every case.
//
// The caller removes other control characters. The op refuses text that is not valid XML text
// or longer than `MAX_FILL_TEXT_LENGTH`.

import {
  contentControlPropertiesContainerOf,
  contentControlPropertiesOf,
  lockForbidsEdit,
} from '../package/content-control-nodes.ts';
import { createNodeIdAllocator, findNode, replaceNode } from '../package/ooxml-edit.ts';
import type { EditOptions } from '../package/ooxml-edit.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { isValidXmlText } from '../package/sinks.ts';
import { isInlineControl } from './content-control-checkbox.ts';
import { valueContent, withParagraphDiff } from './content-control-value-content.ts';
import {
  contentControlEffect,
  contentControlLockAt,
  editedProperties,
  wmlElement,
} from './tree-op-content-controls.ts';
import { propertiesHoldLineBreaks, simpleElement, textElement } from './tree-op-inline-elements.ts';
import { contentControlContentOf } from './tree-op-nodes.ts';
import type { TreeOpRejection, TreeOpResult } from './tree-op-types.ts';

/**
 * Write `text` as the whole value of a text control, with no placeholder.
 *
 * @internal Report fill only. No editor command issues it.
 */
export interface FillContentControlTextOp {
  readonly op: 'fillContentControlText';
  readonly controlId: string;
  /** The value. `\n` is a line break and `\t` a tab. May be empty. */
  readonly text: string;
}

/** The longest value the op writes. Equal to the report fill string limit. */
export const MAX_FILL_TEXT_LENGTH = 32_768;

/** The control types that hold a text value. */
const TEXT_CONTROL_TYPES: ReadonlySet<string> = new Set(['richText', 'plainText', 'untyped']);

function controlFor(
  part: OoxmlPart,
  op: FillContentControlTextOp
): { readonly control: OoxmlNode } | { readonly rejection: TreeOpRejection } {
  if (typeof op.controlId !== 'string' || op.controlId.length === 0) {
    return { rejection: 'unknown-content-control' };
  }
  const control = findNode(part, op.controlId);
  if (!control) return { rejection: 'unknown-content-control' };
  if (control.kind !== 'contentControl') return { rejection: 'not-a-content-control' };
  const properties = contentControlPropertiesOf(control);
  if (!TEXT_CONTROL_TYPES.has(properties.type)) return { rejection: 'typeMismatch' };
  if (properties.dataBinding) return { rejection: 'bound' };
  if (lockForbidsEdit(contentControlLockAt(part, control.id))) return { rejection: 'locked' };
  return { control };
}

export function validateFillContentControlText(
  part: OoxmlPart,
  op: FillContentControlTextOp
): TreeOpRejection | null {
  if (
    typeof op.text !== 'string' ||
    op.text.length > MAX_FILL_TEXT_LENGTH ||
    !isValidXmlText(op.text)
  ) {
    return 'invalidArgs';
  }
  const found = controlFor(part, op);
  return 'rejection' in found ? found.rejection : null;
}

/** The run content of a value: text pieces, `w:br` for `\n`, and `w:tab` for `\t`. */
function valuePieces(text: string, breaks: boolean, nextId: () => string): OoxmlNode[] {
  const pieces: OoxmlNode[] = [];
  let start = 0;
  let pending = '';
  const flush = (end: number) => {
    const piece = pending + text.slice(start, end);
    if (piece.length > 0) pieces.push(textElement(nextId, piece));
    pending = '';
  };
  for (let index = 0; index < text.length; index += 1) {
    const code = text.charCodeAt(index);
    if (code === 0x09) {
      flush(index);
      pieces.push(simpleElement(nextId, 'tab'));
      start = index + 1;
    } else if (code === 0x0a) {
      if (breaks) {
        flush(index);
        pieces.push(simpleElement(nextId, 'br'));
      } else {
        pending += text.slice(start, index) + ' ';
      }
      start = index + 1;
    }
  }
  flush(text.length);
  return pieces;
}

export function applyFillContentControlText(
  part: OoxmlPart,
  op: FillContentControlTextOp,
  options?: EditOptions
): TreeOpResult {
  const rejection = validateFillContentControlText(part, op);
  if (rejection) return { ok: false, reason: rejection };
  const control = (controlFor(part, op) as { readonly control: OoxmlNode }).control;
  if (control.kind === 'textValue') return { ok: false, reason: 'tree-invariant' };
  const properties = contentControlPropertiesOf(control);

  const nextId = createNodeIdAllocator(part);
  const content = contentControlContentOf(control);
  const pieces = (): OoxmlNode[] =>
    valuePieces(op.text, propertiesHoldLineBreaks(properties), nextId);
  const children = valueContent(
    content,
    (face) =>
      ({
        id: nextId(),
        kind: 'run',
        namespaceUri: WML_NAMESPACE_URI,
        localName: 'r',
        prefix: 'w',
        namespaceBindings: [],
        attributes: [],
        children: face ? [face, ...pieces()] : pieces(),
      }) as unknown as OoxmlNode,
    nextId,
    isInlineControl(part, control.id)
  );
  if (!children) return { ok: false, reason: 'unsupported' };

  const sdtPr = contentControlPropertiesContainerOf(control);
  const nextProperties = editedProperties(sdtPr, { showingPlaceholder: false }, nextId);
  const nextContent = {
    ...(content ??
      wmlElement(nextId, 'sdtContent', { kind: 'contentControlContent' as OoxmlNode['kind'] })),
    children,
  } as OoxmlNode;
  const rebuilt = {
    ...control,
    children: [
      nextProperties,
      ...control.children.filter((child) => child.id !== sdtPr?.id && child.id !== content?.id),
      nextContent,
    ],
  } as OoxmlNode;

  const written = replaceNode(part, control.id, rebuilt, options);
  if (!written.ok) {
    return { ok: false, reason: 'tree-invariant', detail: JSON.stringify(written.issues) };
  }
  return {
    ok: true,
    part: written.part,
    effect: withParagraphDiff(
      contentControlEffect(control.id, 'flow-structural'),
      control,
      rebuilt
    ),
  };
}
