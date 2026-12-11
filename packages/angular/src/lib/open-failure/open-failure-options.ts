import type { TemplateRef } from '@angular/core';
import type { DocxOpenFailure } from '../report/report-open-failure';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import type {
  DocxEditorOpenFailureMessage,
  DocxOpenFailureTemplateContext,
} from './open-failure.component';

/**
 * The options of the open-failure dialog in `<docx-editor>`. Each field sets the input or output
 * of `<docx-editor-open-failure>` with the same name.
 *
 * @public
 */
export interface DocxEditorOpenFailureOptions {
  /** The dialog title. Defaults to the translated `openFailure.title`. */
  readonly title?: string;
  /** Your own message in place of the packaged one. */
  readonly message?: DocxEditorOpenFailureMessage;
  /** Show the stable error code below the message. Defaults to `true`. */
  readonly showCode?: boolean;
  /** The label of the **Close** button. Defaults to the translated `common.close`. */
  readonly closeLabel?: string;
  /** Show the packaged **Close** button. Defaults to `true`. */
  readonly showClose?: boolean;
  /** Your own buttons before **Close**. A `docxOpenFailureActions` template wins. */
  readonly actions?: TemplateRef<DocxOpenFailureTemplateContext>;
  /** Your own dialog content in place of the packaged header, message, and buttons. */
  readonly content?: TemplateRef<DocxOpenFailureTemplateContext>;
  /** Classes for the dialog element, after the packaged `docx-dialog` class. */
  readonly className?: string;
  /** Inline styles for the dialog element. */
  readonly styles?: Readonly<Record<string, string>>;
  /** Your own labels. Defaults to the active translations. */
  readonly t?: TFunction;
  /** Receives the refused open when the user closes the dialog. */
  readonly onDismiss?: (failure: DocxOpenFailure) => void;
}
