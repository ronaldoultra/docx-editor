// Text-block insertion and drop-target checks for `<docx-editor-text-blocks>`.
//
// Every function here works over the public `Editor` contract only. The engine resolves the
// pointer (`positionAtPoint`), moves the selection (`setSelection`), and inserts the content
// (`paste` for a block with `html`, otherwise `pasteWithoutFormatting`; after `insertTextBox` and
// before `fitTextBoxToText` in text box mode). Block HTML goes only to the engine, never into the DOM. Nothing here reads the
// global `document`: a caller passes the host document of the editor, so pop-out windows and
// iframes work.

import type {
  Editor,
  EditorPointPosition,
  EditorSelectionRange,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import {
  applyTextBlockBoxStyle,
  mergeTextBlockBoxStyle,
  type DocxTextBlockBoxStyle,
} from './text-block-box-style';

/**
 * How a text block enters the document. `'text'` inserts only the plain text at the target.
 * `'textbox'` inserts a floating text box anchored to the target paragraph, with the text in it.
 * @public
 */
export type DocxTextBlockInsertMode = 'text' | 'textbox';

/**
 * A reusable block of text that the host application owns and passes to the text-blocks pane.
 * @public
 */
export interface DocxTextBlock {
  /** A stable id for the block. */
  readonly id: string;
  /** The card title. */
  readonly name: string;
  /**
   * Plain text of the block. Each `\n` starts a new paragraph. It is inserted when `html` is
   * absent, goes with `html` as the plain clipboard flavor, and is what the pane filter matches.
   */
  readonly text: string;
  /**
   * Optional rich form of the block: bold, italic, underline, color, font, size, lists, and
   * several paragraphs. It enters the document through the engine `paste` command, which
   * sanitizes it like any pasted HTML. The pane never renders it; do not bind it to
   * `[innerHTML]` in a custom card template either.
   */
  readonly html?: string;
  /** Optional short summary shown on the card instead of raw `text`. */
  readonly description?: string;
  /** Optional group label for filtering or grouping cards. */
  readonly category?: string;
  /**
   * Optional fill and outline of the text box that `'textbox'` mode inserts. Each field is over
   * the same field of the pane default (`textBoxStyle`). `'text'` mode ignores it.
   */
  readonly boxStyle?: DocxTextBlockBoxStyle;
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
  readonly mode: DocxTextBlockInsertMode;
  readonly result: DocxTextBlockInsertResult;
  readonly point?: Readonly<{ x: number; y: number }>;
}

const HEADER_FOOTER_SELECTOR = '[data-docx-hf]';
const TABLE_SELECTOR = '.docx-table-fragment, .docx-table-cell';
const TABLE_FRAGMENT_SELECTOR = '.docx-table-fragment';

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
 * Check whether a text block can drop at client pixels `(clientX, clientY)` in `mode`.
 *
 * The check never moves the selection. In `'text'` mode any editable text position is valid,
 * a table cell included. `'textbox'` mode also refuses suggesting mode, a header, footer, or
 * note story, and a table. Pass the host document of the editor (for example from
 * `injectEditorHostDocument()`) to outline a closed header or footer band, or a table, under
 * the pointer.
 * @public
 */
export function evaluateTextBlockDropTarget(
  editor: Editor,
  clientX: number,
  clientY: number,
  hostDocument?: Document | null,
  mode: DocxTextBlockInsertMode = 'text'
): DocxTextBlockDropTarget {
  const snapshot = editor.snapshot();
  if (!snapshot.editable) return invalid('readOnly');
  if (mode === 'textbox') {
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
  if (mode === 'textbox') {
    const cell = hit?.closest(TABLE_SELECTOR);
    if (cell) return invalid('insideTable', rectOf(cell.closest(TABLE_FRAGMENT_SELECTOR) ?? cell));
  }
  return { valid: true, position };
}

function fromExec(result: ExecResult): DocxTextBlockInsertResult {
  return result.ok ? { ok: true } : { ok: false, reason: result.reason };
}

function richHtmlOf(block: DocxTextBlock): string | null {
  return typeof block.html === 'string' && block.html.length > 0 ? block.html : null;
}

/** True when the block has text or HTML to put in a box. @internal */
export function textBlockHasContent(block: DocxTextBlock): boolean {
  return block.text.length > 0 || richHtmlOf(block) !== null;
}

/**
 * Insert the content of `block` at the selection. A block with `html` goes through the engine
 * rich paste lane; a paste that changes nothing falls back to the plain text, so a block never
 * inserts nothing without a reason. A block without `html` inserts its plain text.
 */
function insertContent(editor: Editor, block: DocxTextBlock): DocxTextBlockInsertResult {
  const html = richHtmlOf(block);
  const plain = (): DocxTextBlockInsertResult =>
    fromExec(editor.exec({ type: 'pasteWithoutFormatting', text: block.text }));
  if (html === null) return plain();
  const pasted = editor.exec({ type: 'paste', text: block.text, html });
  if (pasted.ok && !pasted.changed && block.text.length > 0) return plain();
  return fromExec(pasted);
}

/**
 * Insert a block at the current selection in `mode`.
 *
 * A block with `html` runs the engine `paste` command with `block.text` and `block.html`, so it
 * keeps its formatting and the engine sanitizes the HTML. A block without `html` runs
 * `pasteWithoutFormatting` with `block.text`, with the formatting of the target paragraph, and
 * each `\n` starts a new paragraph.
 *
 * `'text'` (default) inserts at the selection: one undo step. `'textbox'` runs `insertTextBox`,
 * then inserts into the new text box, then sizes the box to its text with `fitTextBoxToText`,
 * then styles the box with `setShapeFill` and `setShapeOutline` (`block.boxStyle` over
 * `textBoxStyle`, the pane default): five undo steps. Without a style, the box is transparent
 * and has no outline. The caret then goes back into the box.
 *
 * The fitted box is as wide as the longest line of the text, plus the insets, at most half the
 * page width; a longer line wraps there. Its height follows the text, also when you type, and its
 * width stays fixed. A block without content keeps the default box size. A fit or style that the
 * engine refuses is skipped and never refuses the text: the box keeps its size or its default
 * look. A style value that is not valid is skipped too. The engine opens its rich paste lane only
 * in the body story, so in a text box an `html` block arrives as its plain flavor, `text`, with
 * its paragraphs but without run formatting. When the engine refuses the content after
 * `insertTextBox`, the empty text box stays and the result reports the refusal.
 *
 * A refused result carries `'readOnly'` or the engine refusal message, for example
 * `'unsupported-content'` for HTML that the clipboard lane cannot use.
 * @public
 */
export function insertDocxTextBlock(
  editor: Editor,
  block: DocxTextBlock,
  mode: DocxTextBlockInsertMode = 'text',
  textBoxStyle?: DocxTextBlockBoxStyle | null
): DocxTextBlockInsertResult {
  return insertBlock(editor, block, mode, textBoxStyle, undefined, undefined);
}

/** A margin-relative box position in points, as `insertTextBox` takes it. @public */
export interface DocxTextBlockBoxPosition {
  /** The left edge, in points from the left edge of the margin box. */
  readonly leftPt: number;
  /** The top edge, in points from the top edge of the margin box. */
  readonly topPt: number;
}

function insertBlock(
  editor: Editor,
  block: DocxTextBlock,
  mode: DocxTextBlockInsertMode,
  textBoxStyle: DocxTextBlockBoxStyle | null | undefined,
  at: { readonly clientX: number; readonly clientY: number } | undefined,
  position: DocxTextBlockBoxPosition | undefined
): DocxTextBlockInsertResult {
  if (mode === 'textbox') {
    const content = textBlockHasContent(block);
    // A box with content fits its text: `a:spAutoFit`, then the width of its longest line.
    const command = {
      type: 'insertTextBox' as const,
      ...(at ? { at } : {}),
      ...(at && position ? { position } : {}),
      ...(content ? { fit: 'text' as const } : {}),
    };
    const allowed = editor.can(command);
    if (!allowed.ok) return { ok: false, reason: allowed.reason };
    const box = fromExec(editor.exec(command));
    if (!box.ok) return box;
    const filled = content ? insertContent(editor, block) : box;
    if (!filled.ok) return filled;
    // A refused fit keeps the starting size; the text stays.
    if (content) editor.exec({ type: 'fitTextBoxToText' });
    applyTextBlockBoxStyle(editor, mergeTextBlockBoxStyle(textBoxStyle, block.boxStyle));
    return filled;
  }
  if (!editor.snapshot().editable) return { ok: false, reason: 'readOnly' };
  const inserted = insertContent(editor, block);
  if (inserted.ok) editor.focus();
  return inserted;
}

function restoreSelection(editor: Editor, previous: EditorSelectionRange | null): void {
  if (previous) editor.exec({ type: 'setSelection', range: previous });
}

/**
 * Insert a text block at client pixels `(clientX, clientY)` in `mode`.
 *
 * In `'text'` mode the text goes in at the text position under the point. In `'textbox'` mode
 * the box anchors there too: its left edge is at the point, its top edge aligns with the top of
 * the nearest line, and the box stays on the page. With `position`, the box anchors to the
 * margin at that place instead, as a snapped drop gives it.
 *
 * An invalid target returns its reason and changes neither the document nor the selection.
 * When the engine refuses after the selection moved, the previous selection comes back.
 * `textBoxStyle` is the default box style in `'textbox'` mode; see {@link insertDocxTextBlock}.
 * @public
 */
export function insertDocxTextBlockAtPoint(
  editor: Editor,
  block: DocxTextBlock,
  clientX: number,
  clientY: number,
  hostDocument?: Document | null,
  mode: DocxTextBlockInsertMode = 'text',
  textBoxStyle?: DocxTextBlockBoxStyle | null,
  position?: DocxTextBlockBoxPosition
): DocxTextBlockInsertResult {
  const target = evaluateTextBlockDropTarget(editor, clientX, clientY, hostDocument, mode);
  if (!target.valid) return { ok: false, reason: target.reason };

  const previous = editor.getSelectionRange();
  const { paragraphId, offset } = target.position;
  const caret = { blockId: paragraphId, offset };
  const moved = editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
  if (!moved.ok) {
    restoreSelection(editor, previous);
    return { ok: false, reason: moved.reason };
  }

  const at = mode === 'textbox' ? { clientX, clientY } : undefined;
  const result = insertBlock(editor, block, mode, textBoxStyle, at, position);
  if (!result.ok) restoreSelection(editor, previous);
  return result;
}

let capturedBlocks = 0;

/** A new block id, unique in this page session. @internal */
export function newTextBlockId(): string {
  capturedBlocks += 1;
  return `text-block-${Date.now().toString(36)}-${capturedBlocks.toString(36)}`;
}

/**
 * Read the selected text as a new block draft, or `null` for a collapsed or empty selection.
 * The id is new on each call, so the host can store the draft as it is. The draft has no `html`:
 * `query({ type: 'selectedText' })` is the only public read of the selection, so the formatting
 * of the selection is not kept. When the engine contract gives an HTML form of the selection,
 * fill `html` from it here.
 * @internal
 */
export function textBlockFromSelection(
  editor: Editor,
  name: string,
  options?: Pick<DocxTextBlock, 'category' | 'description'>
): DocxTextBlock | null {
  const text = editor.query({ type: 'selectedText' });
  if (text.length === 0) return null;
  return {
    id: newTextBlockId(),
    name,
    text,
    ...(options?.category !== undefined ? { category: options.category } : {}),
    ...(options?.description !== undefined ? { description: options.description } : {}),
  };
}
