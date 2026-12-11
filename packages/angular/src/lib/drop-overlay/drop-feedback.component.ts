import { ChangeDetectionStrategy, Component, computed, input, type Signal } from '@angular/core';

/** The badge offset from the pointer, in px. */
const BADGE_OFFSET = 14;

/**
 * A region to outline, in client pixels of the host window.
 *
 * @internal
 */
export interface DocxDropFeedbackRect {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

/**
 * The pane that owns the feedback. It names the `data-` attributes of the outline and of the
 * status, so each pane keeps its own selectors.
 *
 * @internal
 */
export type DocxDropFeedbackVariant = 'text-block' | 'field';

/**
 * Where the badge goes: beside the pointer, or at the top left of the outlined region.
 *
 * @internal
 */
export function dropFeedbackBadge(
  point: Readonly<{ x: number; y: number }> | null,
  rect: DocxDropFeedbackRect | null
): Readonly<{ x: number; y: number }> {
  if (point) return { x: point.x + BADGE_OFFSET, y: point.y + BADGE_OFFSET };
  return rect ? { x: rect.left, y: rect.top } : { x: 0, y: 0 };
}

/**
 * Live feedback for an invalid drop. It outlines the refused region with a dashed danger border
 * and shows a translated reason in a badge near the pointer.
 *
 * Both parts use client pixels of the host window, so they use `position: fixed`. The feedback
 * never takes pointer events, so the drag and the pages under it work as before. The status
 * region stays in the DOM while it is empty, so screen readers announce each new reason. The
 * feedback is furniture: it is `contenteditable=false`, outside the pages, and not saved.
 *
 * @internal
 */
@Component({
  selector: 'docx-drop-feedback',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    contenteditable: 'false',
    'data-docx-drop-feedback': '',
    style: 'display: contents',
  },
  template: `
    @if (rect(); as box) {
      <div
        data-docx-drop-invalid-rect
        aria-hidden="true"
        style="position: fixed; box-sizing: border-box; pointer-events: none; z-index: 60; border: 2px dashed var(--doc-danger); border-radius: 4px; background-color: color-mix(in srgb, var(--doc-error-bg) 55%, transparent)"
        [attr.data-docx-text-block-invalid-rect]="textBlock() ? '' : null"
        [attr.data-docx-field-drop-invalid-rect]="textBlock() ? null : ''"
        [style.left.px]="box.left"
        [style.top.px]="box.top"
        [style.width.px]="box.width"
        [style.height.px]="box.height"
      ></div>
    }
    <div
      data-docx-drop-status
      role="status"
      aria-live="polite"
      style="position: fixed; pointer-events: none; z-index: 61; max-width: 280px; padding: 4px 8px; border-radius: 4px; font-size: 12px; line-height: 16px; color: var(--doc-danger); background-color: var(--doc-error-bg); border: 1px solid var(--doc-danger); box-shadow: var(--doc-shadow)"
      [attr.data-docx-text-block-drop-status]="textBlock() ? '' : null"
      [attr.data-docx-field-drop-status]="textBlock() ? null : ''"
      [style.display]="message() ? 'block' : 'none'"
      [style.left.px]="badge().x"
      [style.top.px]="badge().y"
      [textContent]="message()"
    ></div>
  `,
})
export class DocxDropFeedbackComponent {
  /** The translated reason. An empty string hides the badge. */
  readonly message = input('');
  /** The region to outline, or `null` for no outline. */
  readonly rect = input<DocxDropFeedbackRect | null>(null);
  /** The pointer, in client pixels. The badge follows it. */
  readonly point = input<Readonly<{ x: number; y: number }> | null>(null);
  /** The pane that owns the feedback. */
  readonly variant = input<DocxDropFeedbackVariant>('text-block');

  /** Whether the text-block selectors apply. */
  readonly textBlock: Signal<boolean> = computed(() => this.variant() === 'text-block');

  /** Where the badge goes. */
  readonly badge: Signal<Readonly<{ x: number; y: number }>> = computed(() =>
    dropFeedbackBadge(this.point(), this.rect())
  );
}
