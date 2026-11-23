// File › Print state for one menu bar. A port of the Vue adapter's `useMenuPrint`.
import { afterNextRender, signal, untracked, type Injector, type Signal } from '@angular/core';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import {
  ChromeExportError,
  ChromePrintError,
  hostDocumentOf,
  initialChromePrintSettings,
  runChromePrint,
  type ChromeExportHandlers,
  type ChromePrintJob,
  type ChromePrintSettings,
  type DocxEditorInstance,
  type ResolvedChromePrintSettings,
} from '@docx-editor.dev/core/editor';

/** The sources that the print state reads. @internal */
export interface MenuPrintSources {
  readonly editor: Signal<DocxEditorInstance | null>;
  readonly exporters: () => ChromeExportHandlers | undefined;
  /** False when the host turns the popup off. A failure then ends the session at once. */
  readonly feedback: () => boolean;
  /** True when the popup first shows the print settings form. */
  readonly settingsStep: () => boolean;
  readonly t: Signal<TFunction>;
  /** The injector of the bar, to wait for the render that removes the popup. */
  readonly injector: Injector;
}

/**
 * File › Print: converts through the PDF handler, then opens the browser print dialog. With the
 * settings step on, the popup first shows the print settings form, and the conversion starts
 * when the user confirms. Otherwise the popup shows only while the PDF is prepared and after a
 * failure.
 *
 * The popup stays up while the PDF loads and closes before printing starts. It is modal, and a
 * modal dialog makes the rest of the page, including the print frame, inert.
 *
 * The PDF stays loaded until the next print or until the bar is destroyed: removing a frame
 * while the browser still prints from it can cancel the printout, and an Open PDF tab can still
 * read its URL.
 *
 * @internal
 */
export class MenuPrintState {
  /** True while the PDF handler converts the document. */
  readonly pending = signal(false);
  /** The translated failure text, or an empty string. */
  readonly error = signal('');
  /** The object URL of the converted PDF after a failure, or an empty string. */
  readonly url = signal('');
  /** True while the popup shows. */
  readonly visible = signal(false);
  /** True from File › Print until the session ends, also while the popup is hidden. */
  readonly active = signal(false);
  /** The current session, so the popup renders a new instance for each print. */
  readonly session = signal<object>({});
  /** True while the settings form shows, before the conversion starts. */
  readonly choosing = signal(false);
  /** The settings that the form shows. */
  readonly settings = signal<ResolvedChromePrintSettings>(initialChromePrintSettings(null));

  // The current session. Closing the popup clears it, so a conversion that finishes afterward
  // sees a stale session and discards its PDF instead of printing.
  private current: object | null = null;
  private job: ChromePrintJob | null = null;
  private container: Element | Document | undefined;

  constructor(private readonly sources: MenuPrintSources) {}

  /** End the session: the popup closes, and a late conversion discards its PDF. */
  readonly close = (): void => {
    this.current = null;
    this.active.set(false);
    this.visible.set(false);
    this.pending.set(false);
    this.choosing.set(false);
  };

  /** Change one or both settings of the form. */
  readonly changeSettings = (change: ChromePrintSettings): void => {
    this.settings.update((settings) => ({ ...settings, ...change }));
  };

  /** Start the conversion with the settings of the form. A second call does nothing. */
  readonly confirm = (): void => {
    if (this.current && untracked(this.choosing)) {
      void this.convert(this.current, untracked(this.settings));
    }
  };

  /** Start a print session. The hidden print frame goes into `target`. */
  async execute(target?: Element | Document): Promise<void> {
    const editor = untracked(this.sources.editor);
    if (!editor || this.current) return;
    const token = {};
    this.current = token;
    this.container = target;
    this.job?.dispose();
    this.job = null;
    this.session.set(token);
    this.active.set(true);
    this.visible.set(true);
    this.error.set('');
    this.url.set('');
    // Without a popup there is no form, so printing starts with the current view. Without a
    // PDF handler, the setup error shows at once instead of after the form.
    if (
      !this.sources.settingsStep() ||
      !this.sources.feedback() ||
      !this.sources.exporters()?.pdf
    ) {
      await this.convert(token, {});
      return;
    }
    this.settings.set(initialChromePrintSettings(editor.snapshot()));
    this.pending.set(false);
    this.choosing.set(true);
  }

  /** End the session and the job: the frame leaves and the URL is revoked. */
  destroy(): void {
    this.current = null;
    this.job?.dispose();
    this.job = null;
  }

  private async convert(token: object, chosen: ChromePrintSettings): Promise<void> {
    const editor = untracked(this.sources.editor);
    if (!editor || this.current !== token) return;
    this.choosing.set(false);
    this.pending.set(true);
    try {
      const prepared = await runChromePrint(
        editor,
        this.sources.exporters(),
        this.container ?? hostDocumentOf(null),
        chosen
      );
      if (this.current !== token) {
        prepared.dispose();
        return;
      }
      this.job = prepared;
      await prepared.print({
        // Remove the popup now, so its modal state is gone when printing starts.
        beforePrint: async () => {
          // Cancel while the PDF loaded: stop before the print dialog opens.
          if (this.current !== token) throw new ChromePrintError('print-ended');
          this.visible.set(false);
          await new Promise<void>((resolve) =>
            afterNextRender(() => resolve(), { injector: this.sources.injector })
          );
        },
      });
      if (this.current === token) this.close();
    } catch (cause) {
      if (this.current !== token) return;
      if (!this.sources.feedback()) {
        // No popup reports it, so the failure goes where a failed save goes.
        console.error('[docx-editor] print failed', cause);
        this.close();
        return;
      }
      this.pending.set(false);
      this.url.set(this.job?.url ?? '');
      this.error.set(this.failure(cause));
      this.visible.set(true);
    }
  }

  private failure(cause: unknown): string {
    const t = untracked(this.sources.t);
    if (cause instanceof ChromeExportError) return t('toolbar.printPdfMissing');
    if (cause instanceof ChromePrintError) {
      if (cause.code === 'pdf-viewer-unavailable') return t('toolbar.printNoViewer');
      if (cause.code === 'pdf-load-failed') return t('toolbar.printLoadFailed');
      if (cause.code === 'print-refused') return t('toolbar.printRefused');
    }
    return t('toolbar.printFailedMessage', {
      message: cause instanceof Error ? cause.message : String(cause),
    });
  }
}
