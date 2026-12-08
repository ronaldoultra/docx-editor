import { ChangeDetectionStrategy, Component, computed, input, type Signal } from '@angular/core';
import {
  DocxDropFeedbackComponent,
  dropFeedbackBadge,
} from '../drop-overlay/drop-feedback.component';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import type {
  DocxTextBlockDropReason,
  DocxTextBlockDropTarget,
  DocxTextBlockInvalidRect,
} from './text-block-insert';

/**
 * Live feedback for an invalid text-block drop. It outlines the refused region (`invalidRect`)
 * with a dashed danger border and shows the translated reason in a badge near the pointer.
 *
 * Both parts use client pixels of the host window, so they use `position: fixed`. The overlay
 * never takes pointer events, so the drag and the pages under it work as before. The status
 * region stays in the DOM while it is empty, so screen readers announce each new reason.
 *
 * @example
 * ```html
 * <docx-editor-text-block-drop-overlay [target]="dropTarget()" [point]="pointer()" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-text-block-drop-overlay',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxDropFeedbackComponent],
  host: {
    contenteditable: 'false',
    'data-docx-text-block-drop-overlay': '',
    style: 'display: contents',
  },
  template: `
    <docx-drop-feedback
      variant="text-block"
      [message]="message()"
      [rect]="rect()"
      [point]="point()"
    />
  `,
})
export class DocxEditorTextBlockDropOverlayComponent {
  /** The latest drop target. A valid target or `null` hides the overlay. */
  readonly target = input<DocxTextBlockDropTarget | null>(null);
  /** The pointer, in client pixels. The badge follows it. */
  readonly point = input<Readonly<{ x: number; y: number }> | null>(null);
  /** Custom label translator. Falls back to the root translator and active catalog. */
  readonly t = input<DocxEditorTranslate | undefined>(undefined);

  private readonly label: Signal<DocxEditorTranslate> = injectFormControlLabel();

  /** The refusal reason, or `null` while the target is valid or absent. */
  readonly reason: Signal<DocxTextBlockDropReason | null> = computed(() => {
    const target = this.target();
    return target && !target.valid ? target.reason : null;
  });

  /** The region to outline, or `null`. */
  readonly rect: Signal<DocxTextBlockInvalidRect | null> = computed(() => {
    const target = this.target();
    return target && !target.valid ? (target.invalidRect ?? null) : null;
  });

  /** The translated refusal message, or an empty string. */
  readonly message: Signal<string> = computed(() => {
    const reason = this.reason();
    if (!reason) return '';
    const translate = this.t() ?? this.label();
    return translate(`textBlocks.dropErrors.${reason}`);
  });

  /** Where the badge goes: beside the pointer, or at the top of the outlined region. */
  readonly badge: Signal<Readonly<{ x: number; y: number }>> = computed(() =>
    dropFeedbackBadge(this.point(), this.rect())
  );
}
