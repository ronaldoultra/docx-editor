import {
  ChangeDetectionStrategy,
  Component,
  NgZone,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import {
  editorHostDocument,
  isHTMLElementNode,
  type CompareDocumentsDialogSession,
  type RevisionMarkupDialogSession,
  type TextFormFieldDialogSession,
} from '@docx-editor.dev/core/editor';
import { DocxEditorBookmarkDialogComponent } from '../bookmark/bookmark-dialog.component';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { DocxEditorImagePropertiesDialogComponent } from '../images/image-properties-dialog.component';
import { DocxEditorPageSetupDialogComponent } from '../page-setup/page-setup-dialog.component';
import { DocxEditorParagraphDialogComponent } from '../paragraph/paragraph-dialog.component';
import {
  injectDocxEditorPopups,
  type DocxEditorPopup,
  type DocxEditorPopups,
} from '../popups/popup-config';
import { DocxPopupOutletComponent } from '../popups/popup-outlet.component';
import { DocxEditorCompareDocumentsDialogComponent } from '../review/compare-documents-dialog.component';
import { DocxEditorRevisionMarkupDialogComponent } from '../review/revision-markup-dialog.component';
import { DocxEditorSplitCellDialogComponent } from '../split-cell/split-cell-dialog.component';
import { DocxEditorTextFormFieldDialogComponent } from '../text-form-field/text-form-field-dialog.component';
import { DocxEditorWatermarkDialogComponent } from '../watermark/watermark-dialog.component';
import { injectDialogHost, type DocxEditorDialogKind } from './dialog-host';

/**
 * Render the dialog that the root's dialog host has open: the popup registry entry, or the
 * packaged dialog when the registry has no entry. The dialog closes when the engine mounts
 * another document, and when its entry turns to `false`.
 *
 * It also registers the bookmark dialog, the field options dialog, the Track changes options
 * dialog, and the Compare documents dialog with the engine. The engine then opens the bookmark
 * dialog for Insert > Bookmark, Ctrl+Shift+F5, and the `openBookmarkDialog` command, and sends
 * its field options, Track changes options, and Compare documents sessions here.
 *
 * @internal
 */
@Component({
  selector: 'docx-configured-dialogs',
  imports: [
    DocxPopupOutletComponent,
    DocxEditorPageSetupDialogComponent,
    DocxEditorParagraphDialogComponent,
    DocxEditorWatermarkDialogComponent,
    DocxEditorBookmarkDialogComponent,
    DocxEditorSplitCellDialogComponent,
    DocxEditorTextFormFieldDialogComponent,
    DocxEditorImagePropertiesDialogComponent,
    DocxEditorRevisionMarkupDialogComponent,
    DocxEditorCompareDocumentsDialogComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @switch (active()) {
      @case ('pageSetup') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-page-setup-dialog (closed)="close()" />
        }
      }
      @case ('paragraph') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-paragraph-dialog (closed)="close()" />
        }
      }
      @case ('watermark') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-watermark-dialog (closed)="close()" />
        }
      }
      @case ('bookmark') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-bookmark-dialog (closed)="close()" />
        }
      }
      @case ('splitCell') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-split-cell-dialog (closed)="close()" />
        }
      }
      @case ('imageProperties') {
        @if (entry(); as popup) {
          <docx-popup-outlet [entry]="popup" [inputs]="inputs" />
        } @else {
          <docx-editor-image-properties-dialog (closed)="close()" />
        }
      }
    }
    @if (fieldSession(); as session) {
      @if (popups().textFormField; as popup) {
        <docx-popup-outlet [entry]="popup" [inputs]="{ session }" [session]="session" />
      } @else {
        <docx-editor-text-form-field-dialog [session]="session" />
      }
    }
    @if (revisionSession(); as session) {
      @if (popups().revisionMarkup; as popup) {
        <docx-popup-outlet [entry]="popup" [inputs]="{ session }" [session]="session" />
      } @else {
        <docx-editor-revision-markup-dialog [session]="session" />
      }
    }
    @if (compareSession(); as session) {
      @if (popups().compareDocuments; as popup) {
        <docx-popup-outlet [entry]="popup" [inputs]="{ session }" [session]="session" />
      } @else {
        <docx-editor-compare-documents-dialog [session]="session" />
      }
    }
  `,
})
export class DocxConfiguredDialogsComponent {
  private readonly host = injectDialogHost();
  private readonly zone = inject(NgZone);

  /** @internal */
  protected readonly popups: Signal<DocxEditorPopups> = injectDocxEditorPopups();
  /** The open field options session. @internal */
  protected readonly fieldSession = signal<TextFormFieldDialogSession | null>(null);
  /** The open Track changes options session. @internal */
  protected readonly revisionSession = signal<RevisionMarkupDialogSession | null>(null);
  /** The open Compare documents session. @internal */
  protected readonly compareSession = signal<CompareDocumentsDialogSession | null>(null);

  /** @internal */
  protected readonly active: Signal<DocxEditorDialogKind | null> = computed(
    () => this.host?.active() ?? null
  );
  /** The registry entry of the open dialog, or `undefined` for the packaged dialog. @internal */
  protected readonly entry: Signal<DocxEditorPopup<object> | undefined> = computed(() => {
    const kind = this.active();
    const entry = kind ? this.popups()[kind] : undefined;
    return entry === false ? undefined : entry;
  });
  /** @internal */
  protected readonly inputs: Readonly<Record<string, unknown>> = {
    closeHandler: () => this.close(),
  };

  constructor() {
    const editor = injectDocxEditor();
    const generation = injectEditorState(() => editor()?.mountGeneration ?? 0);
    let previous: number | null = null;
    effect(() => {
      const current = generation();
      untracked(() => {
        if (previous !== null && previous !== current) this.close();
        previous = current;
      });
    });
    effect(() => {
      const kind = this.active();
      if (kind && this.popups()[kind] === false) untracked(() => this.close());
    });
    effect(() => {
      const session = this.fieldSession();
      if (session && this.popups().textFormField === false) untracked(() => session.cancel());
    });
    effect(() => {
      const session = this.revisionSession();
      if (session && this.popups().revisionMarkup === false) untracked(() => session.cancel());
    });
    effect(() => {
      const session = this.compareSession();
      if (session && this.popups().compareDocuments === false) untracked(() => session.cancel());
    });
    this.registerBookmarkDialog();
    this.registerFieldOptions();
    this.registerRevisionMarkup();
    this.registerCompareDocuments();
  }

  /**
   * Answer the engine's `openBookmarkDialog` request. A `false` entry registers nothing, so the
   * command reports itself disabled instead of doing nothing.
   */
  private registerBookmarkDialog(): void {
    const editor = injectDocxEditor();
    const off = computed(() => this.popups().bookmark === false);
    effect((onCleanup) => {
      const instance = editor();
      const host = this.host;
      if (!instance || !host || off()) return;
      const dispose = untracked(() =>
        instance.setBookmarkChrome({
          onRequest: () => {
            // A menu row closes as the dialog opens. The trigger of its menu outlives it.
            const focused = editorHostDocument(instance).activeElement;
            const trigger = isHTMLElementNode(focused)
              ? focused.closest('[data-menu]')?.querySelector<HTMLElement>('.docx-menubar__trigger')
              : null;
            this.zone.run(() => host.open('bookmark', trigger ?? null));
          },
        })
      );
      onCleanup(dispose);
    });
  }

  /** Render the engine's field options sessions: the registry entry, or the packaged dialog. */
  private registerFieldOptions(): void {
    const editor = injectDocxEditor();
    effect((onCleanup) => {
      const instance = editor();
      if (!instance) return;
      const dispose = untracked(() =>
        instance.setTextFormFieldChrome(
          {
            onRequest: (session) =>
              this.zone.run(() => {
                this.close();
                if (untracked(this.popups).textFormField === false) {
                  session.cancel();
                  return;
                }
                this.fieldSession.set(session);
                session.signal.addEventListener(
                  'abort',
                  () => {
                    if (untracked(this.fieldSession) === session) {
                      this.zone.run(() => this.fieldSession.set(null));
                    }
                  },
                  { once: true }
                );
              }),
          },
          { fallback: true }
        )
      );
      onCleanup(() => {
        dispose();
        untracked(this.fieldSession)?.cancel();
        this.fieldSession.set(null);
      });
    });
  }

  /** Render the engine's Track changes options sessions: the registry entry, or the dialog. */
  private registerRevisionMarkup(): void {
    const editor = injectDocxEditor();
    effect((onCleanup) => {
      const instance = editor();
      if (!instance) return;
      const dispose = untracked(() =>
        instance.setRevisionMarkupChrome(
          {
            onRequest: (session) =>
              this.zone.run(() => {
                this.close();
                if (untracked(this.popups).revisionMarkup === false) {
                  session.cancel();
                  return;
                }
                this.revisionSession.set(session);
                session.signal.addEventListener(
                  'abort',
                  () => {
                    if (untracked(this.revisionSession) === session) {
                      this.zone.run(() => this.revisionSession.set(null));
                    }
                  },
                  { once: true }
                );
              }),
          },
          { fallback: true }
        )
      );
      onCleanup(() => {
        dispose();
        untracked(this.revisionSession)?.cancel();
        this.revisionSession.set(null);
      });
    });
  }

  /** Render the engine's Compare documents sessions: the registry entry, or the dialog. */
  private registerCompareDocuments(): void {
    const editor = injectDocxEditor();
    effect((onCleanup) => {
      const instance = editor();
      if (!instance) return;
      const dispose = untracked(() =>
        instance.setCompareDocumentsChrome(
          {
            onRequest: (session) =>
              this.zone.run(() => {
                this.close();
                if (untracked(this.popups).compareDocuments === false) {
                  session.cancel();
                  return;
                }
                this.compareSession.set(session);
                session.signal.addEventListener(
                  'abort',
                  () => {
                    if (untracked(this.compareSession) === session) {
                      this.zone.run(() => this.compareSession.set(null));
                    }
                  },
                  { once: true }
                );
              }),
          },
          { fallback: true }
        )
      );
      onCleanup(() => {
        dispose();
        untracked(this.compareSession)?.cancel();
        this.compareSession.set(null);
      });
    });
  }

  /** @internal */
  protected close(): void {
    this.host?.close();
  }
}
