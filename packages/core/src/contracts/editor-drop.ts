/**
 * A point resolved in the mounted editor's active story.
 * Keep this exact object for `insertImage.at`; copies do not retain its identity guard.
 * Document edits, reloads, and scope changes invalidate the insertion target.
 * @public
 */
export interface EditorPointPosition {
  readonly part: string;
  readonly paragraphId: string;
  readonly offset: number;
}

/** The native drag event in browser hosts. @public */
export type EditorHostDragEvent = typeof globalThis extends {
  readonly DragEvent: { readonly prototype: infer E };
}
  ? E
  : object;

/**
 * A drag over a valid position in the active story.
 * Call `event.preventDefault()` synchronously to accept a custom payload.
 * A drop handler must read its payload before it returns.
 * @public
 */
export interface EditorDropEvent {
  readonly position: EditorPointPosition;
  readonly event: EditorHostDragEvent;
}

/** Pointer reads and edge scrolling for a host drag onto the pages. @public */
export interface EditorPointerDrag {
  /**
   * Resolve client pixels in the active story without moving the selection.
   * Returns null outside that story, while detached, and for unsupported text boxes.
   * Pass the exact result to `insertImage.at` before the document or scope changes.
   */
  positionAtPoint(clientX: number, clientY: number): EditorPointPosition | null;
  /**
   * Scroll the pages while a host drag, such as a pane entry that drags onto the page, holds
   * the pointer near the top or bottom edge of the scroll container. Call it on each pointer
   * move of the drag; it keeps scrolling while the pointer stays still, and it stops at the
   * end of the content. It uses the same edge zone and speed as a native drop. Call
   * {@link EditorPointerDrag.stopDragAutoScroll} when the drag ends. Does nothing while
   * detached.
   */
  dragAutoScroll(clientX: number, clientY: number): void;
  /** Stop the scrolling of {@link EditorPointerDrag.dragAutoScroll}. */
  stopDragAutoScroll(): void;
}
