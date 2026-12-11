import { computed, untracked, type Signal } from '@angular/core';
import type { Editor, ViewScope } from '@docx-editor.dev/core/contracts/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/** The view scope of an open footnote or endnote. @public */
export type NoteScope = Extract<ViewScope, { kind: 'note' }>;

/** The note numbering of the caret section, as the engine resolves it. @public */
export type NotePropertiesState = Exclude<ReturnType<Editor['getNotePropertiesState']>, null>;

type NoteNumberingSide = NotePropertiesState['footnote'];
type AuthoredNoteNumbering = NonNullable<NoteNumberingSide['documentAuthored']>;

function authoredEqual(
  a: AuthoredNoteNumbering | undefined,
  b: AuthoredNoteNumbering | undefined
): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.pos === b.pos &&
    a.numFmt === b.numFmt &&
    a.numStart === b.numStart &&
    a.numRestart === b.numRestart
  );
}

function sideEqual(a: NoteNumberingSide, b: NoteNumberingSide): boolean {
  return (
    a.resolved.pos === b.resolved.pos &&
    a.resolved.numFmt === b.resolved.numFmt &&
    a.resolved.numStart === b.resolved.numStart &&
    a.resolved.numRestart === b.resolved.numRestart &&
    authoredEqual(a.documentAuthored, b.documentAuthored) &&
    authoredEqual(a.sectionAuthored, b.sectionAuthored)
  );
}

function notePropertiesEqual(
  a: NotePropertiesState | null,
  b: NotePropertiesState | null
): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.sectionIndex === b.sectionIndex &&
    sideEqual(a.footnote, b.footnote) &&
    sideEqual(a.endnote, b.endnote)
  );
}

/**
 * A read-only signal of the open footnote or endnote, such as `{ kind: 'note', id: 'footnote:1' }`.
 * It is `null` while the caret is in another story or without an engine. Call it in an
 * injection context.
 *
 * @example
 * ```ts
 * readonly note = injectNoteScopeState();
 * readonly editingNote = computed(() => this.note() !== null);
 * ```
 *
 * @public
 */
export function injectNoteScopeState(): Signal<NoteScope | null> {
  const editor = injectDocxEditor();
  // A new value after each engine change, so the scope read runs again.
  const revision = injectEditorState((snapshot) => snapshot);
  return computed(
    () => {
      revision();
      const current = editor();
      const scope = current ? untracked(() => current.getActiveScope()) : null;
      return scope?.kind === 'note' ? scope : null;
    },
    { equal: (a, b) => a === b || (a !== null && b !== null && a.id === b.id) }
  );
}

/**
 * A read-only signal of the note numbering of the caret section: the resolved format, start,
 * restart, and position of footnotes and endnotes, and the values that the document and the
 * section set. It is `null` without an engine. Call it in an injection context.
 *
 * @public
 */
export function injectNotePropertiesState(): Signal<NotePropertiesState | null> {
  const editor = injectDocxEditor();
  const revision = injectEditorState((snapshot) => snapshot);
  return computed(
    () => {
      revision();
      const current = editor();
      return current ? untracked(() => current.getNotePropertiesState()) : null;
    },
    { equal: notePropertiesEqual }
  );
}
