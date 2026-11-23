import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import {
  hostWindowOf,
  isElementNode,
  listenForMenuDismiss,
  listenForOutsidePress,
  noteMenuScopeOf,
  type DocxEditorInstance,
  type HostWindow,
} from '@docx-editor.dev/core/editor';
import { localizeDisabledReason, type TFunction } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectScopedChromeAnchor } from '../header-footer/scoped-chrome-anchor';
import { injectTranslation } from '../i18n';
import {
  injectDocxEditorPopups,
  type DocxEditorPopup,
  type DocxEditorPopups,
} from '../popups/popup-config';
import { DocxPopupOutletComponent } from '../popups/popup-outlet.component';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { DocxEditorNotePreviewComponent } from './note-preview.component';
import { DocxEditorNotePropertiesDialogComponent } from './note-properties-dialog.component';
import { injectNoteScopeState, type NoteScope } from './note-scope-state';
import { DocxEditorNotesContextMenuComponent } from './notes-context-menu.component';

const SCROLLER = '.docx-editor__scroll-container';
const NOTE_SCOPE_RE = /^(footnote|endnote):(-?\d{1,10})$/;
/** The hover time before a reference mark shows its note. */
const PREVIEW_DELAY_MS = 400;

/** The kind and id of a note scope id such as `footnote:1`. */
type ParsedNoteScope = {
  readonly noteKind: 'footnote' | 'endnote';
  readonly noteId: number;
};

function parseNoteScopeId(id: string): ParsedNoteScope | null {
  const match = NOTE_SCOPE_RE.exec(id);
  if (!match) return null;
  const noteId = Number(match[2]);
  if (!Number.isInteger(noteId)) return null;
  return { noteKind: match[1] as 'footnote' | 'endnote', noteId };
}

/** The inputs of the note hover preview. */
type NotePreviewInputs = {
  readonly scopeId: string;
  readonly text: string;
  readonly x: number;
  readonly y: number;
};

/** The note that the menu is open on, and the pointer position. */
type NoteMenuAnchor = {
  readonly scopeId: string;
  readonly x: number;
  readonly y: number;
};

/** The inputs of the notes context menu. */
type NotesMenuInputs = NoteMenuAnchor &
  ParsedNoteScope & {
    readonly deleteHandler: () => void;
    readonly convertHandler: () => void;
    readonly convertAllHandler: () => void;
    readonly openPropertiesHandler: () => void;
    readonly closeHandler: () => void;
    readonly deleteEnabled: boolean;
    readonly convertEnabled: boolean;
    readonly convertAllEnabled: boolean;
    readonly deleteDisabledReason: string | undefined;
    readonly convertDisabledReason: string | undefined;
    readonly convertAllDisabledReason: string | undefined;
  };

function isTouchPrimary(node: Node): boolean {
  const view = hostWindowOf(node);
  if (typeof view.matchMedia !== 'function') return false;
  return view.matchMedia('(pointer: coarse)').matches;
}

/**
 * The note chrome: the bar on the open footnote or endnote, the hover preview of a reference
 * mark, the menu that a right-click on a note shows, and the note properties dialog.
 *
 * A click on a reference mark opens its note. A click on the mark at the start of a note goes
 * back to the body. A right-click on a reference mark, or on a note that is not open, shows the
 * note menu. A right-click in the open note leaves the press to the document menu, so one press
 * opens one menu. The menu closes on a press outside it, Escape, Tab, and a scroll.
 *
 * The popup registry entries `notePreview`, `notesContextMenu`, and `noteProperties` replace
 * the packaged parts. `false` turns one off. Put the chrome inside `<docx-editor-viewport>`,
 * beside `<docx-editor-content>`. The packaged `<docx-editor>` shows it with its chrome.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-notes-chrome />
 *   <docx-editor-content />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-notes-chrome',
  imports: [
    DocxPopupOutletComponent,
    DocxEditorNotePreviewComponent,
    DocxEditorNotesContextMenuComponent,
    DocxEditorNotePropertiesDialogComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <div
      data-docx-notes-chrome=""
      data-testid="docx-notes-chrome"
      [class]="className() ?? ''"
      [attr.aria-hidden]="idle() ? 'true' : null"
    >
      @if (activeNote(); as note) {
        <div
          #banner
          class="docx-context-bar docx-notes-chrome__banner"
          role="region"
          data-testid="docx-notes-banner"
          [attr.aria-label]="t()('notes.chromeAriaLabel')"
          [attr.data-note-scope]="note.id"
          [style]="anchor()"
          style="z-index: 50"
        >
          <span class="docx-context-bar__title">{{ regionLabel() }}</span>
          <div #options class="docx-hf-chrome__options">
            <button
              type="button"
              class="docx-context-bar__options-trigger"
              data-testid="docx-notes-options"
              aria-haspopup="menu"
              [attr.aria-expanded]="optionsOpen()"
              (mousedown)="guard($event)"
              (click)="optionsOpen.set(!optionsOpen())"
            >
              {{ t()('headerFooter.options') }}
            </button>
            @if (optionsOpen()) {
              <div class="docx-hf-chrome__options-menu" role="menu" (mousedown)="guard($event)">
                <button
                  type="button"
                  role="menuitem"
                  class="docx-hf-chrome__menu-item"
                  data-testid="docx-notes-properties"
                  (click)="openProperties()"
                >
                  {{ t()('dialogs.footnoteProperties.title') }}
                </button>
                <div class="docx-hf-chrome__menu-separator" role="separator"></div>
                <button
                  type="button"
                  role="menuitem"
                  class="docx-hf-chrome__menu-item"
                  data-testid="docx-notes-close"
                  (click)="closeNote()"
                >
                  {{ t()('common.close') }}
                </button>
              </div>
            }
          </div>
        </div>
      }
      @if (preview(); as current) {
        @if (popups().notePreview !== undefined) {
          <docx-popup-outlet [entry]="popupEntry('notePreview')" [inputs]="current" />
        } @else {
          <docx-editor-note-preview
            [scopeId]="current.scopeId"
            [text]="current.text"
            [x]="current.x"
            [y]="current.y"
          />
        }
      }
      @if (menuInputs(); as current) {
        <div #menuHost data-docx-notes-menu-host="" style="display: contents">
          @if (popups().notesContextMenu !== undefined) {
            <docx-popup-outlet [entry]="popupEntry('notesContextMenu')" [inputs]="current" />
          } @else {
            <docx-editor-notes-context-menu
              [scopeId]="current.scopeId"
              [noteKind]="current.noteKind"
              [noteId]="current.noteId"
              [x]="current.x"
              [y]="current.y"
              [deleteHandler]="current.deleteHandler"
              [convertHandler]="current.convertHandler"
              [convertAllHandler]="current.convertAllHandler"
              [openPropertiesHandler]="current.openPropertiesHandler"
              [closeHandler]="current.closeHandler"
              [deleteEnabled]="current.deleteEnabled"
              [convertEnabled]="current.convertEnabled"
              [convertAllEnabled]="current.convertAllEnabled"
              [deleteDisabledReason]="current.deleteDisabledReason"
              [convertDisabledReason]="current.convertDisabledReason"
              [convertAllDisabledReason]="current.convertAllDisabledReason"
            />
          }
        </div>
      }
      @if (propertiesOpen()) {
        @if (popups().noteProperties !== undefined) {
          <docx-popup-outlet [entry]="popupEntry('noteProperties')" [inputs]="propertiesInputs" />
        } @else {
          <docx-editor-note-properties-dialog
            [closeHandler]="propertiesInputs.closeHandler"
            [applyHandler]="propertiesInputs.applyHandler"
          />
        }
      }
    </div>
  `,
})
export class DocxEditorNotesChromeComponent {
  /** Extra classes for the chrome element. */
  readonly className = input<string | undefined>(undefined);

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly popups: Signal<DocxEditorPopups> = injectDocxEditorPopups();
  /** @internal */
  protected readonly activeNote: Signal<NoteScope | null> = injectNoteScopeState();
  /** @internal */
  protected readonly optionsOpen = signal(false);
  /** @internal */
  protected readonly propertiesOpen = signal(false);
  /** @internal */
  protected readonly preview: WritableSignal<{
    readonly scopeId: string;
    readonly text: string;
    readonly x: number;
    readonly y: number;
  } | null> = signal<NotePreviewInputs | null>(null);
  /** @internal */
  protected readonly propertiesInputs: {
    readonly closeHandler: () => void;
    readonly applyHandler: (command: EditorCommand) => void;
  } = {
    closeHandler: () => this.zone.run(() => this.propertiesOpen.set(false)),
    applyHandler: (command) =>
      this.zone.run(() => {
        this.runNoteCommand(command);
        this.propertiesOpen.set(false);
      }),
  };

  private readonly editor = injectDocxEditor();
  private readonly zone = inject(NgZone);
  private readonly host: HTMLElement = inject(ElementRef).nativeElement;
  /** A new value after each engine change, so the gates and the event root run again. */
  private readonly revision = injectEditorState((snapshot) => snapshot);
  private readonly banner = viewChild<ElementRef<HTMLElement>>('banner');
  private readonly options = viewChild<ElementRef<HTMLElement>>('options');
  private readonly menuHost = viewChild<ElementRef<HTMLElement>>('menuHost');
  private readonly menu = signal<NoteMenuAnchor | null>(null);
  /** The pending preview and the window that issued it, so a moved editor still cancels it. */
  private hideTimer: { readonly win: HostWindow; readonly id: number } | null = null;

  /** @internal */
  protected readonly anchor: Signal<Readonly<Record<string, string>>> = injectScopedChromeAnchor(
    computed(() => this.banner()?.nativeElement),
    (viewport) => this.findActiveNoteArea(viewport),
    'story-label'
  );
  /** @internal */
  protected readonly idle: Signal<boolean> = computed(
    () => !this.activeNote() && !this.menu() && !this.propertiesOpen()
  );
  /** "Footnote 1" for the open note. @internal */
  protected readonly regionLabel: Signal<string> = computed(() => {
    const note = this.activeNote();
    const parsed = note ? parseNoteScopeId(note.id) : null;
    if (!parsed) return '';
    const t = this.t();
    return t('notes.editingRegion', {
      kind: t(parsed.noteKind === 'footnote' ? 'notes.footnoteKind' : 'notes.endnoteKind'),
      number: parsed.noteId,
    });
  });
  /** @internal */
  protected readonly menuInputs: Signal<{
    readonly scopeId: string;
    readonly x: number;
    readonly y: number;
    readonly noteKind: 'footnote' | 'endnote';
    readonly noteId: number;
    readonly deleteHandler: () => void;
    readonly convertHandler: () => void;
    readonly convertAllHandler: () => void;
    readonly openPropertiesHandler: () => void;
    readonly closeHandler: () => void;
    readonly deleteEnabled: boolean;
    readonly convertEnabled: boolean;
    readonly convertAllEnabled: boolean;
    readonly deleteDisabledReason: string | undefined;
    readonly convertDisabledReason: string | undefined;
    readonly convertAllDisabledReason: string | undefined;
  } | null> = computed((): NotesMenuInputs | null => {
    this.revision();
    const anchor = this.menu();
    const parsed = anchor ? parseNoteScopeId(anchor.scopeId) : null;
    if (!anchor || !parsed || this.popups().notesContextMenu === false) return null;
    const remove = this.gate({
      type: 'deleteNote',
      noteKind: parsed.noteKind,
      noteId: parsed.noteId,
    });
    const convert = this.gate({
      type: 'convertNote',
      fromKind: parsed.noteKind,
      noteId: parsed.noteId,
    });
    const convertAll = this.gate({ type: 'convertAllNotes', fromKind: parsed.noteKind });
    return {
      ...anchor,
      ...parsed,
      deleteHandler: () => this.zone.run(() => this.runNoteCommand(remove.command)),
      convertHandler: () => this.zone.run(() => this.runNoteCommand(convert.command)),
      convertAllHandler: () => this.zone.run(() => this.runNoteCommand(convertAll.command)),
      openPropertiesHandler: () =>
        this.zone.run(() => {
          this.menu.set(null);
          this.openProperties();
        }),
      closeHandler: () => this.zone.run(() => this.menu.set(null)),
      deleteEnabled: remove.enabled,
      convertEnabled: convert.enabled,
      convertAllEnabled: convertAll.enabled,
      deleteDisabledReason: remove.reason,
      convertDisabledReason: convert.reason,
      convertAllDisabledReason: convertAll.reason,
    };
  });

  /** The element that gets the note events: the scroll container beside the chrome. */
  private readonly eventRoot = computed(() => {
    this.revision();
    if (!this.editor()) return null;
    return (
      this.host.closest<HTMLElement>(SCROLLER) ??
      this.host.parentElement?.querySelector<HTMLElement>(SCROLLER) ??
      this.host.closest<HTMLElement>('.docx-editor')
    );
  });

  constructor() {
    // A turned-off entry closes its part.
    effect(() => {
      const popups = this.popups();
      untracked(() => {
        if (popups.noteProperties === false) this.propertiesOpen.set(false);
        if (popups.notesContextMenu === false) this.menu.set(null);
        if (popups.notePreview === false) this.clearPreview();
      });
    });
    // Leaving the note closes the options menu.
    effect(() => {
      if (!this.activeNote()) untracked(() => this.optionsOpen.set(false));
    });
    effect((onCleanup) => {
      const popup = this.optionsOpen() ? this.options()?.nativeElement : undefined;
      if (!popup) return;
      onCleanup(
        listenForOutsidePress({
          popup,
          close: () => this.zone.run(() => this.optionsOpen.set(false)),
        })
      );
    });
    effect((onCleanup) => {
      const root = this.eventRoot();
      const editor = this.editor();
      if (!root || !editor) return;
      onCleanup(this.zone.runOutsideAngular(() => this.listen(root, editor)));
    });
    // Close the menu when the user moves on: a press outside, Escape, Tab, a scroll, or the
    // window losing focus. The host wraps a custom menu too, so it closes the same way.
    const menuOpen = computed(() => this.menuInputs() !== null);
    effect((onCleanup) => {
      if (!menuOpen()) return;
      const menuHost = this.menuHost()?.nativeElement;
      onCleanup(
        listenForMenuDismiss({
          host: menuHost ?? this.host,
          contains: (node) => this.menuHost()?.nativeElement.contains(node) === true,
          close: (restoreFocus) =>
            this.zone.run(() => {
              this.menu.set(null);
              if (restoreFocus) this.editor()?.focus();
            }),
        })
      );
    });
  }

  /** The registry entry with the given id. @internal */
  protected popupEntry(
    id: 'notePreview' | 'notesContextMenu' | 'noteProperties'
  ): DocxEditorPopup<object> | undefined {
    return this.popups()[id];
  }

  /** Keep presses on the bar from moving the document caret. @internal */
  protected guard(event: Event): void {
    guardToolbarMousedown(event);
  }

  /** @internal */
  protected openProperties(): void {
    this.optionsOpen.set(false);
    if (untracked(this.popups).noteProperties !== false) this.propertiesOpen.set(true);
  }

  /** @internal */
  protected closeNote(): void {
    this.optionsOpen.set(false);
    this.editor()?.setActiveScope({ kind: 'body' });
  }

  private runNoteCommand(command: EditorCommand): void {
    this.editor()?.exec(command);
    this.menu.set(null);
  }

  private gate(command: EditorCommand): {
    readonly command: EditorCommand;
    readonly enabled: boolean;
    readonly reason: string | undefined;
  } {
    const editor = this.editor();
    if (!editor) return { command, enabled: false, reason: undefined };
    const result = untracked(() => editor.can(command));
    return {
      command,
      enabled: result.ok,
      reason: result.ok
        ? undefined
        : (localizeDisabledReason(result.reason ?? null, this.t()) ?? undefined),
    };
  }

  private findActiveNoteArea(viewport: HTMLElement): HTMLElement | null {
    const scope = untracked(this.activeNote);
    if (!scope) return null;
    const active =
      [...viewport.querySelectorAll<HTMLElement>('[data-docx-note][data-docx-note-scope]')].find(
        (candidate) => candidate.dataset.docxNoteScope === scope.id
      ) ?? null;
    return active?.closest<HTMLElement>('[data-docx-notes]') ?? active;
  }

  private clearPreview(): void {
    if (this.hideTimer) this.hideTimer.win.clearTimeout(this.hideTimer.id);
    this.hideTimer = null;
    if (untracked(this.preview)) this.zone.run(() => this.preview.set(null));
  }

  /** Listen for the note gestures on `root`. Returns the function that removes the listeners. */
  private listen(root: HTMLElement, editor: DocxEditorInstance): () => void {
    const onClick = (event: MouseEvent): void => {
      if (!isElementNode(event.target)) return;
      const reference = event.target.closest<HTMLElement>('[data-docx-note-ref]');
      const scopeId = reference?.dataset.docxNoteScope;
      if (scopeId) {
        event.preventDefault();
        this.clearPreview();
        this.zone.run(() => {
          this.menu.set(null);
          editor.setActiveScope({ kind: 'note', id: scopeId });
        });
        return;
      }
      if (event.target.closest('[data-docx-note-mark-back]')) {
        event.preventDefault();
        this.clearPreview();
        this.zone.run(() => {
          this.menu.set(null);
          editor.setActiveScope({ kind: 'body' });
        });
      }
    };
    // Capture, so the claim lands before the document menu's own listener on the scroller.
    // A press in the note being edited is left to the document menu: one press, one menu.
    const onContextMenu = (event: MouseEvent): void => {
      if (untracked(this.popups).notesContextMenu === false) return;
      const scopeId = noteMenuScopeOf(event.target, editor.getActiveScope());
      if (!scopeId) return;
      event.preventDefault();
      this.clearPreview();
      this.zone.run(() => this.menu.set({ scopeId, x: event.clientX, y: event.clientY }));
    };
    const onPointerOver = (event: Event): void => {
      const target = event.target;
      if (!isElementNode(target) || isTouchPrimary(target)) return;
      const reference = target.closest<HTMLElement>('[data-docx-note-ref]');
      const scopeId = reference?.dataset.docxNoteScope;
      if (!reference || !scopeId || untracked(this.popups).notePreview === false) {
        this.clearPreview();
        return;
      }
      const text =
        editor.getNotePreviewText(scopeId) ??
        reference.getAttribute('aria-description') ??
        untracked(this.t)('notes.previewFallback');
      const rect = reference.getBoundingClientRect();
      if (this.hideTimer) this.hideTimer.win.clearTimeout(this.hideTimer.id);
      const win = hostWindowOf(reference);
      this.hideTimer = {
        win,
        id: win.setTimeout(() => {
          this.hideTimer = null;
          this.zone.run(() =>
            this.preview.set({ scopeId, text, x: rect.left, y: rect.bottom + 4 })
          );
        }, PREVIEW_DELAY_MS),
      };
    };
    const onScroll = (): void => this.clearPreview();
    root.addEventListener('click', onClick);
    root.addEventListener('contextmenu', onContextMenu, true);
    root.addEventListener('pointerover', onPointerOver);
    root.addEventListener('scroll', onScroll, true);
    return () => {
      root.removeEventListener('click', onClick);
      root.removeEventListener('contextmenu', onContextMenu, true);
      root.removeEventListener('pointerover', onPointerOver);
      root.removeEventListener('scroll', onScroll, true);
      this.clearPreview();
    };
  }
}
