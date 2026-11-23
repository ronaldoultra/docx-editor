// The text field of the shape and chart parts: it applies on Enter or blur and shows the
// object's value otherwise. Text that the engine refuses stays in the field with its reason, and
// Escape restores the value. The Vue twin is `ChartField` in
// `packages/vue/src/editor/charts/chart-fields.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  booleanAttribute,
  computed,
  input,
  linkedSignal,
} from '@angular/core';
import { popupId } from '../toolbar/toolbar-popup';

/** A field's commit: null when the text applied, else the reason. @internal */
export type ChartFieldCommit = (text: string) => string | null;

/** @internal */
@Component({
  selector: 'label[docxChartField]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-chart-pane__field' },
  template: `@if (visibleLabel()) {
      <span class="docx-chart-pane__label">{{ visibleLabel() }}</span>
    }
    <input
      #field
      class="docx-dialog__input"
      [attr.aria-label]="label()"
      [attr.inputmode]="numeric() ? 'decimal' : null"
      [attr.aria-invalid]="error() !== null"
      [attr.aria-describedby]="described()"
      [value]="draft() ?? value()"
      [disabled]="disabled()"
      [attr.data-row]="row() ?? null"
      [attr.data-draft]="draft() !== null"
      (input)="draft.set(field.value)"
      (blur)="commitDraft()"
      (keydown)="onKeydown($event)"
    />
    @if (error() !== null) {
      <span class="docx-chart-pane__error" [id]="errorId">{{ error() }}</span>
    }`,
})
export class DocxChartFieldComponent {
  /** Unsaved text stays while this key stays the same. */
  readonly draftKey = input.required<string>();
  /** The accessible name of the field. */
  readonly label = input.required<string>();
  /** A label shown over the field. */
  readonly visibleLabel = input<string | undefined>(undefined);
  /** The value the object shows. */
  readonly value = input.required<string>();
  readonly numeric = input(false, { transform: booleanAttribute });
  readonly disabled = input(false, { transform: booleanAttribute });
  /** The ids of more text that describes the field. */
  readonly describedBy = input<string | undefined>(undefined);
  /** The row of a list field, for the focus after a removal. */
  readonly row = input<number | undefined>(undefined);
  /** Applies the typed text. */
  readonly commit = input.required<ChartFieldCommit>();

  /** @internal */
  protected readonly errorId = popupId('chart-field-error');
  /** @internal */
  protected readonly draft = linkedSignal<string, string | null>({
    source: this.draftKey,
    computation: () => null,
  });
  /** @internal */
  protected readonly error = linkedSignal<string, string | null>({
    source: this.draftKey,
    computation: () => null,
  });
  /** @internal */
  protected readonly described = computed(
    () =>
      [this.error() !== null ? this.errorId : null, this.describedBy() ?? null]
        .filter(Boolean)
        .join(' ') || null
  );

  /** @internal */
  protected commitDraft(): void {
    const draft = this.draft();
    if (draft === null) return;
    if (draft === this.value()) return this.reset();
    const refused = this.commit()(draft);
    if (refused === null) this.reset();
    else this.error.set(refused);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key === 'Enter') this.commitDraft();
    if (event.key === 'Escape' && this.draft() !== null) {
      event.stopPropagation();
      this.reset();
    }
  }

  private reset(): void {
    this.draft.set(null);
    this.error.set(null);
  }
}
