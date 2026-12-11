// The headings of the document, with no UI. The Headings tab of the navigation pane uses it.

import { computed, signal, untracked, type Signal } from '@angular/core';
import type { Editor } from '@docx-editor.dev/core/contracts/editor';
import { goToHeading } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/** One heading of the document outline. @public */
export type OutlineHeading = ReturnType<Editor['getOutline']>[number];

/** A heading and its depth below the highest heading level in the document. @public */
export interface OutlineHeadingItem {
  readonly heading: OutlineHeading;
  readonly depth: number;
}

/** What {@link injectDocumentOutline} returns. @public */
export interface DocumentOutlineResult {
  /** The headings, in document order. */
  readonly headings: Signal<readonly OutlineHeading[]>;
  /** The headings with their depth, for an indented list. */
  readonly items: Signal<readonly OutlineHeadingItem[]>;
  /** The block id of the heading that `goTo` went to last, or `null`. */
  readonly selectedBlockId: Signal<string | null>;
  /** Put the caret at the heading text and show it. */
  readonly goTo: (blockId: string) => void;
  /** True when the document has no headings. */
  readonly isEmpty: Signal<boolean>;
}

const EMPTY_HEADINGS: readonly OutlineHeading[] = Object.freeze([]);

const sameHeadings = (a: readonly OutlineHeading[], b: readonly OutlineHeading[]): boolean =>
  a.length === b.length &&
  a.every(
    (heading, index) =>
      heading.blockId === b[index]!.blockId &&
      heading.level === b[index]!.level &&
      heading.text === b[index]!.text
  );

/**
 * The headings of the enclosing editor root's document. They follow each change. Call it in an
 * injection context.
 *
 * @public
 */
export function injectDocumentOutline(): DocumentOutlineResult {
  const editor = injectDocxEditor();
  const selected = signal<string | null>(null);
  const headings = injectEditorState((snapshot): readonly OutlineHeading[] => {
    const instance = editor();
    if (!instance || snapshot.isLoading) return EMPTY_HEADINGS;
    return untracked(() => instance.getOutline());
  }, sameHeadings);

  const items = computed((): readonly OutlineHeadingItem[] => {
    const list = headings();
    if (list.length === 0) return [];
    let min = list[0]!.level;
    for (const heading of list) if (heading.level < min) min = heading.level;
    return list.map((heading) => ({ heading, depth: heading.level - min }));
  });

  const goTo = (blockId: string) => {
    const instance = untracked(editor);
    if (!instance || typeof blockId !== 'string' || blockId.length === 0) return;
    // The engine puts the caret at the heading text, after a leading page break.
    goToHeading(instance, blockId);
    selected.set(blockId);
  };

  return {
    headings,
    items,
    selectedBlockId: selected.asReadonly(),
    goTo,
    isEmpty: computed(() => headings().length === 0),
  };
}
