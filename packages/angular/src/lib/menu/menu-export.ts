// File > Export state for one menu bar: it converts through the host's handler, downloads the
// result, and keeps the progress and failure for the export popup.
import { signal, untracked, type Signal } from '@angular/core';
import {
  ChromeExportError,
  runChromeExport,
  type ChromeExportFormat,
  type ChromeExportHandlers,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { download, downloadName } from './download';

/** The sources that the export state reads when an export starts. @internal */
export interface MenuExportSources {
  readonly editor: Signal<DocxEditorInstance | null>;
  readonly exporters: () => ChromeExportHandlers | undefined;
  readonly fileName: () => string | undefined;
  readonly t: Signal<TFunction>;
  /** A node of the bar: the download link is clicked in its document. */
  readonly owner: () => Node | null;
}

/** @internal */
export class MenuExportState {
  /** True while a conversion runs. */
  readonly pending = signal(false);
  /** The translated failure text, or an empty string. */
  readonly error = signal('');
  /** The format of the last export. */
  readonly format = signal<ChromeExportFormat>('pdf');
  /** True while the popup shows. */
  readonly visible = signal(false);
  /** A new object for each export, so the popup renders a new instance. */
  readonly session = signal<object>({});

  constructor(private readonly sources: MenuExportSources) {}

  /** Hide the popup. The conversion goes on. */
  readonly dismiss = (): void => this.visible.set(false);

  /** Convert to `format` and download the result. */
  async execute(format: ChromeExportFormat): Promise<void> {
    const editor = untracked(this.sources.editor);
    if (!editor || untracked(this.pending)) return;
    const name = this.sources.fileName();
    this.session.set({});
    this.format.set(format);
    this.visible.set(true);
    this.pending.set(true);
    this.error.set('');
    try {
      const result = await runChromeExport(editor, format, this.sources.exporters());
      download(
        result.bytes.slice().buffer,
        downloadName(name).replace(/\.docx$/, `.${result.extension}`),
        result.mimeType,
        this.sources.owner()
      );
      this.visible.set(false);
    } catch (cause) {
      const t = untracked(this.sources.t);
      this.visible.set(true);
      this.error.set(
        cause instanceof ChromeExportError
          ? t(
              cause.format === 'markdown'
                ? 'toolbar.exportMarkdownMissing'
                : 'toolbar.exportPdfMissing'
            )
          : t('toolbar.exportFailed', {
              message: cause instanceof Error ? cause.message : String(cause),
            })
      );
    } finally {
      this.pending.set(false);
    }
  }
}
