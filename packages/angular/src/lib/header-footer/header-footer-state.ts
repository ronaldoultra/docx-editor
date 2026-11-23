import { computed, untracked, type Signal } from '@angular/core';
import type { HeaderFooterState } from '@docx-editor.dev/core/contracts/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/** Whether two header and footer states hold the same values. */
function headerFooterEqual(a: HeaderFooterState | null, b: HeaderFooterState | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.editing === b.editing &&
    a.sectionIndex === b.sectionIndex &&
    a.variant === b.variant &&
    a.rId === b.rId &&
    a.partName === b.partName &&
    a.inherited === b.inherited &&
    a.titlePage === b.titlePage &&
    a.evenAndOddHeaders === b.evenAndOddHeaders &&
    a.headerDistanceTwips === b.headerDistanceTwips &&
    a.footerDistanceTwips === b.footerDistanceTwips
  );
}

/**
 * A read-only signal of the header and footer state of the caret section: the open region, its
 * variant, "Same as previous", the section options, and the distances from the page edge.
 * `editing` is `null` while the caret is in the body. The signal is `null` without an engine.
 * Call it in an injection context.
 *
 * @example
 * ```ts
 * readonly headerFooter = injectHeaderFooterState();
 * readonly inHeader = computed(() => this.headerFooter()?.editing === 'header');
 * ```
 *
 * @public
 */
export function injectHeaderFooterState(): Signal<HeaderFooterState | null> {
  const editor = injectDocxEditor();
  // A new value after each engine change, so the state read runs again.
  const revision = injectEditorState((snapshot) => snapshot);
  return computed(
    () => {
      revision();
      const current = editor();
      return current ? untracked(() => current.getHeaderFooterState()) : null;
    },
    { equal: headerFooterEqual }
  );
}
