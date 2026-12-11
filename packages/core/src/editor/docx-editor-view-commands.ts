import type {
  CanResult,
  DocumentEditingMode,
  EditorCommand,
  ExecResult,
} from '../contracts/editor.ts';
import { PRO_REVIEW_REASON, type CommandRefusal } from './opening-editing-mode.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { createEditorPopupChrome } from './text-form-field-chrome.ts';
import { bookmarkDialogResult } from './docx-editor-bookmarks.ts';
import { editorError } from './docx-editor-support.ts';
import type { EditorTranslate } from './docx-editor-host-config.ts';
import { createBrandChrome } from './brand-chrome.ts';
import { createReportChrome } from './report-chrome.ts';

/** The English refusal while no keywords pane is registered; `keywords.unavailable` translates it. */
export const NO_KEYWORDS_PANE = 'no keywords pane is registered';

/**
 * Whether a keywords pane is mounted, and whether it is open. The adapters paint the pane; the
 * engine holds only these two facts. While no pane is registered, `toggleKeywordsPane` refuses,
 * and the last registration's disposal closes the pane. With no document it refuses to open the
 * pane, but it still closes an open one.
 */
export function createKeywordsPaneState(host: {
  readonly changed: () => void;
  readonly translate: () => EditorTranslate | undefined;
  readonly hasDocument: () => boolean;
}) {
  let open = false;
  let registrations = 0;
  return {
    get: () => open,
    /** The refusal while no pane is registered, with the translated reason; else null. */
    refusal(): CanResult | null {
      if (registrations > 0) return null;
      const translated = host.translate()?.('keywords.unavailable');
      const reason =
        translated && translated !== 'keywords.unavailable' ? translated : NO_KEYWORDS_PANE;
      return { ok: false, code: 'unsupported', reason };
    },
    /** The refusal of the next toggle: `refusal()`, or no document to open the pane over. */
    toggleRefusal(): CanResult | null {
      const refused = this.refusal();
      if (refused || open || host.hasDocument()) return refused;
      return { ok: false, code: 'notFound', reason: 'no document is loaded' };
    },
    toggle(): ExecResult {
      const refused = this.toggleRefusal();
      if (refused && !refused.ok) return refused;
      open = !open;
      host.changed();
      return { ok: true, changed: false };
    },
    /** Register a mounted pane; the returned function disposes it once. */
    register(): () => void {
      registrations += 1;
      host.changed();
      let disposed = false;
      return () => {
        if (disposed) return;
        disposed = true;
        registrations -= 1;
        if (registrations === 0) open = false;
        host.changed();
      };
    },
  };
}

/** View commands remain available in a read-only document, but never after destruction. */
export function canEditorViewCommand(
  command: EditorCommand,
  destroyed: boolean,
  reviewEnabled: boolean,
  editingModeRefusal: (mode: DocumentEditingMode) => CommandRefusal | null
): CanResult | null {
  if (
    command.type !== 'toggleReviewPane' &&
    command.type !== 'toggleParagraphMarks' &&
    command.type !== 'toggleBookmarks' &&
    command.type !== 'toggleRulers' &&
    command.type !== 'toggleKeywordsPane' &&
    command.type !== 'setEditingMode'
  )
    return null;
  if (destroyed) return { ok: false, code: 'notFound', reason: 'the editor was destroyed' };
  if (command.type === 'toggleReviewPane' && !reviewEnabled)
    return { ok: false, code: 'unsupported', reason: PRO_REVIEW_REASON };
  if (command.type === 'setEditingMode') return editingModeRefusal(command.mode) ?? { ok: true };
  return { ok: true };
}

/**
 * A per-editor view toggle, independent of the document and its history: paragraph marks,
 * bookmark marks, the rulers, and the keywords pane.
 */
export function createEditorParagraphMarks(onChange: (visible: boolean) => void) {
  let visible = false;
  return {
    get: () => visible,
    toggle: () => {
      visible = !visible;
      onChange(visible);
    },
  };
}

/**
 * The editor's view state and host chrome: paragraph marks, bookmark marks, and the popup
 * chrome registrations, with the commands that read them. None of it is document state.
 */
export function createEditorViews(host: {
  readonly surface: () => PaginatedSurface | null;
  readonly destroyed: () => boolean;
  /** View state changed: publish a new snapshot. */
  readonly changed: () => void;
  readonly emitError: (error: Error) => void;
  /** The host's label translation, for the keywords pane refusal. */
  readonly translate: () => EditorTranslate | undefined;
  /** `canEditorViewCommand` with the editor's own state. */
  readonly capability: (command: EditorCommand) => CanResult | null;
}) {
  // Registrations change what `can` answers for chrome commands, which no snapshot field
  // carries; a counter makes the next snapshot a new reference so chrome re-asks.
  let chromeRevision = 0;
  let settledRevision = 0;
  const chromeChanged = (): void => {
    chromeRevision += 1;
    host.changed();
  };
  const popupChrome = createEditorPopupChrome({
    changed: chromeChanged,
    error: (error) =>
      host.emitError(
        editorError(
          'hostCallback',
          `a bookmark mark callback failed: ${error instanceof Error ? error.message : String(error)}`
        )
      ),
  });
  const paragraphMarks = createEditorParagraphMarks((visible) => {
    host.surface()?.setShowParagraphMarks(visible);
    host.changed();
  });
  const bookmarkMarks = createEditorParagraphMarks((visible) => {
    host.surface()?.bookmarkEditing.setShown(visible);
    host.changed();
  });
  // The adapters paint the rulers; the engine only holds whether they show.
  const rulers = createEditorParagraphMarks(() => host.changed());
  // The adapters paint the keywords pane too; the engine only holds whether it is open. A
  // registration changes what `can` answers, so it counts as a chrome change.
  const keywordsPane = createKeywordsPaneState({
    changed: chromeChanged,
    translate: host.translate,
    hasDocument: () => host.surface() !== null,
  });
  const brands = createBrandChrome({ changed: chromeChanged, translate: host.translate });
  const reports = createReportChrome(chromeChanged);
  return {
    popupChrome: {
      ...popupChrome,
      /** What the `design.brand` control asks of the registered brand list. */
      brands: brands.requests,
      /** What the `report.*` controls ask of the registered designer chrome. */
      reports: reports.requests,
      setters: {
        ...popupChrome.setters,
        setKeywordsPaneChrome: () => keywordsPane.register(),
        setBrandChrome: brands.register,
        setReportChrome: reports.register,
      },
    },
    /** Whether no chrome registration changed since the last call. */
    chromeSettled(): boolean {
      const settled = settledRevision === chromeRevision;
      settledRevision = chromeRevision;
      return settled;
    },
    capability(command: EditorCommand): CanResult | null {
      const capability = host.capability(command);
      if (command.type !== 'toggleKeywordsPane' || !capability?.ok) return capability;
      return keywordsPane.toggleRefusal() ?? capability;
    },
    /** What a surface mounts with. */
    surfaceOptions: () => ({
      showParagraphMarks: paragraphMarks.get(),
      onToggleParagraphMarks: paragraphMarks.toggle,
      showBookmarks: bookmarkMarks.get(),
      ...popupChrome.surfaceOptions,
    }),
    snapshot: () => ({
      showParagraphMarks: paragraphMarks.get(),
      showBookmarks: bookmarkMarks.get(),
      showRulers: rulers.get(),
      showKeywordsPane: keywordsPane.get(),
    }),
    /** `openBookmarkDialog` and `openGoTo`, answered before any document gate; else null. */
    dialog(command: EditorCommand, run: boolean): ExecResult | null {
      if (command.type === 'openGoTo') {
        const goTo = popupChrome.goTo;
        const fromShortcut = command.fromShortcut === true;
        if (fromShortcut && goTo.canOpen() && !goTo.shortcutOn() && !host.destroyed())
          return { ok: false, code: 'unsupported', reason: 'the Go To shortcut is turned off' };
        return bookmarkDialogResult(
          fromShortcut ? { canOpen: goTo.canOpen, open: goTo.openFromShortcut } : goTo,
          host.destroyed(),
          run,
          'Go To view'
        );
      }
      if (command.type !== 'openBookmarkDialog') return null;
      return bookmarkDialogResult(popupChrome.bookmarkDialog, host.destroyed(), run);
    },
    /** Run a mark, ruler, or keywords pane toggle; null for other commands. */
    toggle(command: EditorCommand): ExecResult | null {
      if (command.type === 'toggleParagraphMarks') paragraphMarks.toggle();
      else if (command.type === 'toggleBookmarks') bookmarkMarks.toggle();
      else if (command.type === 'toggleRulers') rulers.toggle();
      else if (command.type === 'toggleKeywordsPane') return keywordsPane.toggle();
      else return null;
      return { ok: true, changed: false };
    },
    /** Whether a mark toggle is on; null for other commands. */
    isActive(command: EditorCommand): boolean | null {
      if (command.type === 'toggleParagraphMarks') return paragraphMarks.get();
      if (command.type === 'toggleBookmarks') return bookmarkMarks.get();
      if (command.type === 'toggleRulers') return rulers.get();
      if (command.type === 'toggleKeywordsPane') return keywordsPane.get();
      return null;
    },
  };
}
