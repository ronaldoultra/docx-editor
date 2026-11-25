// Text-block insertion and drop-target checks for `<docx-editor-text-blocks>`.
//
// Every function here works over the public `Editor` contract only. The engine resolves the
// pointer (`positionAtPoint`), moves the selection (`setSelection`), and inserts content
// (`insertTextBox`, `pasteWithoutFormatting`, `paste`). Nothing here reads the global
// `document`: a caller passes the host document of the editor, so pop-out windows and
// iframes work.

import type {
  Editor,
  EditorPointPosition,
  EditorSelectionRange,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';

/**
 * How a text block enters the document. `'textbox'` inserts a floating text box anchored to
 * the target paragraph. `'flow'` pastes the content into the body text at the target.
 * @public
 */
export type DocxTextBlockKind = 'textbox' | 'flow';

/**
 * A reusable block of text that the host application owns and passes to the text-blocks pane.
 * @public
 */
export interface DocxTextBlock {
  /** A stable id for the block. */
  readonly id: string;
  /** The card title. */
  readonly name: string;
  /** Plain text inserted into the text box (or flow); `\n` creates paragraphs. */
  readonly text: string;
  /** Optional short summary shown on the card instead of raw `text`. */
  readonly description?: string;
  /** Optional rich HTML used only when `kind` is `'flow'`. The engine paste sanitizer cleans it. */
  readonly html?: string;
  /** Insertion mode. Defaults to `'textbox'`. */
  readonly kind?: DocxTextBlockKind;
  /** Optional group label for filtering or grouping cards. */
  readonly category?: string;
}

/**
 * Why a drop target refuses a text block. Each reason has a translated message at
 * `textBlocks.dropErrors.<reason>`.
 * @public
 */
export type DocxTextBlockDropReason =
  'outsidePage' | 'readOnly' | 'suggestingMode' | 'nonBodyStory' | 'insideTable';

/**
 * A region, in client pixels of the host window, that refuses a drop.
 * @public
 */
export interface DocxTextBlockInvalidRect {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

/**
 * The result of {@link evaluateTextBlockDropTarget}. A valid target carries the exact engine
 * position. An invalid target carries the reason and, when known, the region to outline.
 * @public
 */
export type DocxTextBlockDropTarget =
  | {
      readonly valid: true;
      readonly position: EditorPointPosition;
    }
  | {
      readonly valid: false;
      readonly reason: DocxTextBlockDropReason;
      readonly invalidRect?: DocxTextBlockInvalidRect;
    };

/**
 * The outcome of one text-block insertion. `reason` names a {@link DocxTextBlockDropReason}
 * or the engine refusal message.
 * @public
 */
export interface DocxTextBlockInsertResult {
  readonly ok: boolean;
  readonly reason?: string;
}

/**
 * Emitted after a text block is inserted or refused. `point` is present for a drop.
 * @public
 */
export interface DocxTextBlockInsertEvent {
  readonly block: DocxTextBlock;
  readonly result: DocxTextBlockInsertResult;
  readonly point?: Readonly<{ x: number; y: number }>;
}

const TABLE_SELECTOR = '.docx-table-fragment, .docx-table-cell';
const TABLE_FRAGMENT_SELECTOR = '.docx-table-fragment';
const HEADER_FOOTER_SELECTOR = '[data-docx-hf]';

function blockKind(block: DocxTextBlock): DocxTextBlockKind {
  return block.kind ?? 'textbox';
}

function elementAt(
  hostDocument: Document | null | undefined,
  x: number,
  y: number
): Element | null {
  // jsdom and some embedded hosts do not implement `elementFromPoint`.
  if (!hostDocument || typeof hostDocument.elementFromPoint !== 'function') return null;
  return hostDocument.elementFromPoint(x, y);
}

function rectOf(element: Element): DocxTextBlockInvalidRect {
  const rect = element.getBoundingClientRect();
  return { left: rect.left, top: rect.top, width: rect.width, height: rect.height };
}

function invalid(
  reason: DocxTextBlockDropReason,
  invalidRect?: DocxTextBlockInvalidRect
): DocxTextBlockDropTarget {
  return invalidRect ? { valid: false, reason, invalidRect } : { valid: false, reason };
}

/**
 * Check whether a text block can drop at client pixels `(clientX, clientY)`.
 *
 * The check never moves the selection. Pass the editor's host document (for example from
 * `injectEditorHostDocument()`) to find tables and closed header/footer bands under the
 * pointer; without it, only the engine checks run.
 * @public
 */
export function evaluateTextBlockDropTarget(
  editor: Editor,
  block: DocxTextBlock,
  clientX: number,
  clientY: number,
  hostDocument?: Document | null
): DocxTextBlockDropTarget {
  const kind = blockKind(block);
  const snapshot = editor.snapshot();
  if (!snapshot.editable) return invalid('readOnly');
  if (kind === 'textbox') {
    if (snapshot.editingMode === 'suggesting') return invalid('suggestingMode');
    const scope = snapshot.scope.kind;
    if (scope !== 'body' && scope !== 'frame') return invalid('nonBodyStory');
  }

  const position = editor.positionAtPoint(clientX, clientY);
  const hit = elementAt(hostDocument, clientX, clientY);
  if (!position) {
    const band = hit?.closest(HEADER_FOOTER_SELECTOR);
    return invalid('outsidePage', band ? rectOf(band) : undefined);
  }

  if (kind === 'textbox' && hit) {
    const cell = hit.closest(TABLE_SELECTOR);
    if (cell) {
      const table = cell.closest(TABLE_FRAGMENT_SELECTOR) ?? cell;
      return invalid('insideTable', rectOf(table));
    }
  }

  return { valid: true, position };
}

function fromExec(result: ExecResult): DocxTextBlockInsertResult {
  return result.ok ? { ok: true } : { ok: false, reason: result.reason };
}

/**
 * Insert a text block at the current selection.
 *
 * A `'textbox'` block runs `insertTextBox`, then `pasteWithoutFormatting` with `block.text`.
 * A `'flow'` block runs `paste` with `block.text` and, when present, `block.html`.
 * @public
 */
export function insertDocxTextBlock(
  editor: Editor,
  block: DocxTextBlock
): DocxTextBlockInsertResult {
  if (blockKind(block) === 'flow') {
    if (!editor.snapshot().editable) return { ok: false, reason: 'readOnly' };
    const pasted = fromExec(
      editor.exec({
        type: 'paste',
        text: block.text,
        ...(block.html ? { html: block.html } : {}),
      })
    );
    if (pasted.ok) editor.focus();
    return pasted;
  }

  const allowed = editor.can({ type: 'insertTextBox' });
  if (!allowed.ok) return { ok: false, reason: allowed.reason };
  const inserted = fromExec(editor.exec({ type: 'insertTextBox' }));
  if (!inserted.ok || block.text.length === 0) return inserted;
  return fromExec(editor.exec({ type: 'pasteWithoutFormatting', text: block.text }));
}

function restoreSelection(editor: Editor, previous: EditorSelectionRange | null): void {
  if (previous) editor.exec({ type: 'setSelection', range: previous });
}

/**
 * Insert a text block at client pixels `(clientX, clientY)`.
 *
 * An invalid target returns its reason and changes neither the document nor the selection.
 * When the engine refuses after the selection moved, the previous selection comes back.
 * @public
 */
export function insertDocxTextBlockAtPoint(
  editor: Editor,
  block: DocxTextBlock,
  clientX: number,
  clientY: number,
  hostDocument?: Document | null
): DocxTextBlockInsertResult {
  const target = evaluateTextBlockDropTarget(editor, block, clientX, clientY, hostDocument);
  if (!target.valid) return { ok: false, reason: target.reason };

  const previous = editor.getSelectionRange();
  const { paragraphId, offset } = target.position;
  const caret = { blockId: paragraphId, offset };
  const moved = editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
  if (!moved.ok) {
    restoreSelection(editor, previous);
    return { ok: false, reason: moved.reason };
  }

  const result = insertDocxTextBlock(editor, block);
  if (!result.ok) restoreSelection(editor, previous);
  return result;
}

let capturedBlocks = 0;

/**
 * Read the selected text as a new block draft, or `null` for a collapsed or empty selection.
 * The id is new on each call, so the host can store the draft as it is.
 * @internal
 */
export function textBlockFromSelection(
  editor: Editor,
  name: string,
  options?: Pick<DocxTextBlock, 'kind' | 'category' | 'description'>
): DocxTextBlock | null {
  const text = editor.query({ type: 'selectedText' });
  if (text.length === 0) return null;
  capturedBlocks += 1;
  const id = `text-block-${Date.now().toString(36)}-${capturedBlocks.toString(36)}`;
  return {
    id,
    name,
    text,
    ...(options?.kind ? { kind: options.kind } : {}),
    ...(options?.category !== undefined ? { category: options.category } : {}),
    ...(options?.description !== undefined ? { description: options.description } : {}),
  };
}
