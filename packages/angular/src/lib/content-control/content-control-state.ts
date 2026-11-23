import { Injectable, computed, inject, signal, untracked, type Signal } from '@angular/core';
import type { ContentControlSummary } from '@docx-editor.dev/core';
import type { EditorSnapshot, ExecResult } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/** The lock of a content control, as `w:lock` names it. @public */
export type ContentControlLock = 'unlocked' | 'sdtLocked' | 'contentLocked' | 'sdtContentLocked';

/** The chrome slots of the content control group. @public */
export const CONTENT_CONTROL_SLOTS = {
  showAll: 'contentControl.showAll',
  formFill: 'contentControl.formFill',
  inspector: 'contentControl.inspector',
  remove: 'contentControl.remove',
} as const;

/** One slot of {@link CONTENT_CONTROL_SLOTS}. @public */
export type ContentControlSlotId =
  (typeof CONTENT_CONTROL_SLOTS)[keyof typeof CONTENT_CONTROL_SLOTS];

/** The content control at the caret, as the inspector shows it. @public */
export interface ContentControlInspectorState {
  readonly id: string;
  readonly tag: string | null;
  readonly alias: string | null;
  readonly controlType: ContentControlSummary['controlType'];
  /** True when the content of the control is locked. */
  readonly locked: boolean;
  /** True when the control itself cannot be removed. */
  readonly removalLocked: boolean;
  /** True while the control shows its placeholder text. */
  readonly placeholder: boolean;
  /** True when the control is bound to custom XML data. */
  readonly bound: boolean;
  readonly effectiveLock: ContentControlLock | null;
}

/**
 * The content control chrome of one editor root: the control at the caret, the show-all and
 * form-fill toggles, the inspector panel, and the remove action. `injectContentControl()`
 * returns the instance that the root shares, so the toolbar and the inspector agree.
 *
 * @public
 */
export interface ContentControlChrome {
  /** The innermost control at the caret, or `null`. */
  readonly control: Signal<ContentControlInspectorState | null>;
  /** Every content control of the document. */
  readonly controls: Signal<readonly ContentControlSummary[]>;
  /** True while every control shows its boundary. */
  readonly showAll: Signal<boolean>;
  /** True while Tab and Shift+Tab move between the editable controls. */
  readonly formFill: Signal<boolean>;
  /** True while the inspector panel is open. */
  readonly inspectorOpen: Signal<boolean>;
  readonly canSetValue: Signal<boolean>;
  readonly canRemove: Signal<boolean>;
  /** Why `setValue` is refused, or `null`. */
  readonly setValueDisabledReason: Signal<string | null>;
  /** Why `remove` is refused, or `null`. */
  readonly removeDisabledReason: Signal<string | null>;
  setShowAll(show: boolean): void;
  toggleShowAll(): void;
  setFormFill(on: boolean): void;
  toggleFormFill(): void;
  openInspector(): void;
  closeInspector(): void;
  toggleInspector(): void;
  /** Remove the control at the caret and keep its content. */
  remove(): ExecResult;
  /** Set the value of the control at the caret. */
  setValue(value: string): ExecResult;
}

const LOCKED = 'the content control is locked';
const BOUND = 'the content control is bound to external data';
const NOT_FOUND = 'the content control was not found';
const NO_CONTROL = 'no content control at the current selection';
const NO_DOCUMENT = 'no document is loaded';

const removalLockedFrom = (lock: ContentControlLock | null | undefined): boolean =>
  lock === 'sdtLocked' || lock === 'sdtContentLocked';

const contentLockedFrom = (lock: ContentControlLock | null | undefined): boolean =>
  lock === 'contentLocked' || lock === 'sdtContentLocked';

/** Same own keys with `Object.is` values: the flat records that a content control read returns. */
function sameFlatRecord(a: object | null, b: object | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  const keys = Object.keys(a);
  if (keys.length !== Object.keys(b).length) return false;
  return keys.every(
    (key) =>
      Object.prototype.hasOwnProperty.call(b, key) &&
      Object.is((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key])
  );
}

function sameFlatRecords(a: readonly object[], b: readonly object[]): boolean {
  return a.length === b.length && a.every((entry, index) => sameFlatRecord(entry, b[index]!));
}

const sameSnapshot = (a: EditorSnapshot, b: EditorSnapshot): boolean => a === b;

/**
 * The content control chrome of one editor root. The root provides it.
 *
 * @internal
 */
@Injectable()
export class DocxContentControlChrome implements ContentControlChrome {
  private readonly editor = injectDocxEditor();
  /** Moves with each state change that the engine publishes. */
  private readonly tick = injectEditorState((snapshot) => snapshot, sameSnapshot);
  /** Moves after a toggle that the engine does not publish as a change. */
  private readonly toggles = signal(0);
  private readonly open = signal(false);

  private readonly ops = computed(() => this.editor()?.surface?.contentControls ?? null);

  readonly showAll: Signal<boolean> = computed(() => {
    this.tick();
    this.toggles();
    return untracked(() => this.ops()?.showAll() ?? false);
  });

  readonly formFill: Signal<boolean> = computed(() => {
    this.tick();
    this.toggles();
    return untracked(() => this.ops()?.formFill() ?? false);
  });

  readonly control: Signal<ContentControlInspectorState | null> = computed(
    () => {
      this.tick();
      const editor = this.editor();
      const ops = this.ops();
      return untracked(() => (editor ? readControl(editor, ops) : null));
    },
    { equal: sameFlatRecord }
  );

  readonly controls: Signal<readonly ContentControlSummary[]> = computed(
    () => {
      this.tick();
      const editor = this.editor();
      return untracked(() => editor?.query({ type: 'contentControls' }) ?? []);
    },
    { equal: sameFlatRecords }
  );

  readonly inspectorOpen: Signal<boolean> = this.open.asReadonly();

  readonly setValueDisabledReason: Signal<string | null> = computed(() => {
    const current = this.control();
    const ops = this.ops();
    if (!current) return NO_CONTROL;
    return untracked(() => {
      if (ops) {
        const reason = ops.disabledReason(current.id, 'edit');
        if (reason === 'locked') return LOCKED;
        if (reason === 'bound') return BOUND;
        if (reason === 'notFound') return NOT_FOUND;
        return reason;
      }
      if (current.locked) return LOCKED;
      if (current.bound) return BOUND;
      const editor = this.editor();
      if (!editor) return NO_DOCUMENT;
      const allowed = editor.can({ type: 'setContentControlValue', value: '' });
      return allowed.ok ? null : allowed.reason;
    });
  });

  readonly removeDisabledReason: Signal<string | null> = computed(() => {
    const current = this.control();
    const ops = this.ops();
    if (!current) return NO_CONTROL;
    return untracked(() => {
      if (ops) {
        const reason = ops.disabledReason(current.id, 'remove');
        if (reason === 'locked') return LOCKED;
        if (reason === 'notFound') return NOT_FOUND;
        return reason;
      }
      if (current.removalLocked) return LOCKED;
      const editor = this.editor();
      if (!editor) return NO_DOCUMENT;
      const allowed = editor.can({ type: 'removeContentControl' });
      return allowed.ok ? null : allowed.reason;
    });
  });

  readonly canSetValue: Signal<boolean> = computed(
    () => this.control() !== null && this.setValueDisabledReason() === null
  );

  readonly canRemove: Signal<boolean> = computed(
    () => this.control() !== null && this.removeDisabledReason() === null
  );

  setShowAll(show: boolean): void {
    untracked(this.ops)?.setShowAll(show);
    this.toggles.update((count) => count + 1);
  }

  toggleShowAll(): void {
    this.setShowAll(!untracked(this.showAll));
  }

  setFormFill(on: boolean): void {
    untracked(this.ops)?.setFormFill(on);
    this.toggles.update((count) => count + 1);
  }

  toggleFormFill(): void {
    this.setFormFill(!untracked(this.formFill));
  }

  openInspector(): void {
    this.open.set(true);
  }

  closeInspector(): void {
    this.open.set(false);
  }

  toggleInspector(): void {
    this.open.update((open) => !open);
  }

  remove(): ExecResult {
    const editor = untracked(this.editor);
    const ops = untracked(this.ops);
    if (!editor) return { ok: false, code: 'notFound', reason: NO_DOCUMENT };
    if (!ops) return editor.exec({ type: 'removeContentControl' });
    const id = untracked(this.control)?.id;
    if (!id) return { ok: false, code: 'notFound', reason: NO_CONTROL };
    const reason = ops.disabledReason(id, 'remove');
    if (reason) {
      return reason === 'locked'
        ? { ok: false, code: 'locked', reason: LOCKED }
        : { ok: false, code: 'notFound', reason: NOT_FOUND };
    }
    return ops.remove(id)
      ? { ok: true, changed: true }
      : { ok: false, code: 'unsupported', reason: 'the edit was refused' };
  }

  setValue(value: string): ExecResult {
    const editor = untracked(this.editor);
    const ops = untracked(this.ops);
    const current = untracked(this.control);
    if (!editor) return { ok: false, code: 'notFound', reason: NO_DOCUMENT };
    if (ops && current) {
      const reason = ops.disabledReason(current.id, 'edit');
      if (reason === 'bound') return { ok: false, code: 'bound', reason: BOUND };
      if (reason === 'locked') return { ok: false, code: 'locked', reason: LOCKED };
      if (reason) return { ok: false, code: 'notFound', reason: NOT_FOUND };
    }
    return editor.exec({ type: 'setContentControlValue', value });
  }
}

type Ops = NonNullable<DocxEditorInstance['surface']>['contentControls'];

/** Read the control at the caret: the layout boundary when there is one, else the query. */
function readControl(
  editor: DocxEditorInstance,
  ops: Ops | null
): ContentControlInspectorState | null {
  const boundary = ops?.atCaret() ?? null;
  if (boundary) {
    const editReason = ops?.disabledReason(boundary.id, 'edit') ?? null;
    const removeReason = ops?.disabledReason(boundary.id, 'remove') ?? null;
    return {
      id: boundary.id,
      tag: boundary.tag ?? null,
      alias: boundary.alias ?? null,
      controlType: boundary.controlType,
      locked: contentLockedFrom(boundary.effectiveLock) || editReason === 'locked',
      removalLocked: removalLockedFrom(boundary.effectiveLock) || removeReason === 'locked',
      placeholder: boundary.placeholder,
      bound: boundary.bound || editReason === 'bound',
      effectiveLock: boundary.effectiveLock,
    };
  }
  const summary = editor.query({ type: 'contentControlAt' });
  if (!summary) return null;
  const editReason = ops?.disabledReason(summary.id, 'edit') ?? null;
  const removeReason = ops?.disabledReason(summary.id, 'remove') ?? null;
  const canEdit = editor.can({ type: 'setContentControlValue', value: '' });
  const canRemove = editor.can({ type: 'removeContentControl' });
  return {
    id: summary.id,
    tag: summary.tag ?? null,
    alias: summary.alias ?? null,
    controlType: summary.controlType,
    locked:
      summary.locked === true ||
      editReason === 'locked' ||
      (!canEdit.ok && canEdit.code === 'locked'),
    removalLocked: removeReason === 'locked' || (!canRemove.ok && canRemove.code === 'locked'),
    placeholder: false,
    bound: editReason === 'bound' || (!canEdit.ok && canEdit.code === 'bound'),
    effectiveLock: null,
  };
}

/**
 * The content control chrome of the enclosing editor root. Outside a root, it returns a chrome
 * without an editor: every read is empty and every action is refused. Call it in an injection
 * context.
 *
 * @example
 * ```ts
 * readonly contentControl = injectContentControl();
 * ```
 *
 * @public
 */
export function injectContentControl(): ContentControlChrome {
  return inject(DocxContentControlChrome, { optional: true }) ?? new DocxContentControlChrome();
}
