import { ChangeDetectionStrategy, Component, computed, input, type Signal } from '@angular/core';

/**
 * The hover preview of a note reference mark: the note text in a tooltip at viewport
 * coordinates. `<docx-editor-notes-chrome>` renders it after a short hover. Replace it with the
 * `notePreview` popup registry entry, which gets the same inputs.
 *
 * @example
 * ```html
 * <docx-editor-note-preview scopeId="footnote:1" text="A note." [x]="40" [y]="80" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-note-preview',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <div
      role="tooltip"
      data-testid="docx-notes-preview"
      [class]="className() ?? ''"
      [attr.data-note-scope]="scopeId()"
      [style]="position()"
      style="position: fixed; z-index: 100; max-width: 280px; max-height: 40vh; overflow-y: auto; padding: 8px 10px; background: var(--doc-popover-bg); color: var(--doc-popover-fg); border: 1px solid var(--doc-border); box-shadow: 0 4px 16px var(--doc-shadow); font-size: 12px; line-height: 1.4; pointer-events: none"
    >
      {{ text() }}
    </div>
  `,
})
export class DocxEditorNotePreviewComponent {
  /** The note scope id, such as `footnote:1`. */
  readonly scopeId = input.required<string>();
  /** The note text. */
  readonly text = input.required<string>();
  /** The left edge, in viewport pixels. */
  readonly x = input.required<number>();
  /** The top edge, in viewport pixels. */
  readonly y = input.required<number>();
  /** Extra classes for the tooltip. */
  readonly className = input<string | undefined>(undefined);

  /** @internal */
  protected readonly position: Signal<Readonly<Record<string, string>>> = computed(() => ({
    left: `${Math.round(this.x() * 100) / 100}px`,
    top: `${Math.round(this.y() * 100) / 100}px`,
  }));
}
