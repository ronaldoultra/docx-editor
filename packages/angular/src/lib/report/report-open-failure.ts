import { Injectable, computed, signal, type Signal } from '@angular/core';
import type { DocumentOpenFailure } from '@docx-editor.dev/core/contracts/editor';
import type { TemplateFillRejectionCode } from '@docx-editor.dev/core/template';
import type { DocxReportFailure } from './report-fill';

/**
 * A report fill that `<docx-editor>` refused, in the shape of a refused open. The open-failure
 * dialog shows it with the `openFailure.reasons.reportFill` message.
 *
 * @public
 */
export interface DocxReportOpenFailure {
  /** The rejection code of the fill, such as `missing-value`. */
  readonly code: TemplateFillRejectionCode;
  /** Always `'report'`: it picks the message. */
  readonly reason: 'report';
  /** The whole rejection, as `reportFailed` emitted it. */
  readonly rejection: DocxReportFailure;
}

/**
 * What the open-failure dialog shows: a document that the engine refused to open, or a report
 * fill that `<docx-editor>` refused.
 *
 * @public
 */
export type DocxOpenFailure = DocumentOpenFailure | DocxReportOpenFailure;

/**
 * The refused report fill of one `<docx-editor>`, for the open-failure state below it. Outside
 * `<docx-editor>` there is no provider, and only engine refusals show.
 *
 * @internal
 */
@Injectable()
export class DocxReportOpenFailureSource {
  private readonly source = signal<Signal<DocxReportFailure | null> | null>(null);

  /** One frozen object for each refused fill, so a dismiss can compare it by reference. */
  readonly failure: Signal<DocxReportOpenFailure | null> = computed(() => {
    const rejection = this.source()?.() ?? null;
    return rejection
      ? Object.freeze({ code: rejection.code, reason: 'report' as const, rejection })
      : null;
  });

  /** Read the refused fill from `failure`. */
  use(failure: Signal<DocxReportFailure | null>): void {
    this.source.set(failure);
  }
}
