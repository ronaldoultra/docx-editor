// The field shapes every shape and chart part renders as: a color, a list, a text field, and a
// toggle. The host element of each is the part's root (`docx-object-control`), with its label,
// its control, and the disabled reason of a field. The Vue twin is
// `packages/vue/src/editor/objects/object-controls.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  booleanAttribute,
  computed,
  input,
  output,
  type Signal,
} from '@angular/core';
import type { ColorPick, ObjectToggleSlotId } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectOwnScopeClassName } from '../color-mode';
import { DOCX_EDITOR_SCOPED } from '../context';
import { injectTranslation } from '../i18n';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { popupId } from '../toolbar/toolbar-popup';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { DocxChartFieldComponent } from './chart-field.component';
import {
  DocxColorPickerComponent,
  DocxColorPickerContentComponent,
  DocxColorPickerGridComponent,
  DocxColorPickerHexInputComponent,
  DocxColorPickerNoColorComponent,
  DocxColorPickerTriggerComponent,
  type ColorPickerValue,
} from './color-picker.component';
import {
  injectObjectSlot,
  objectSlotIcon,
  type ObjectControlVariant,
  type ObjectSlotBinding,
  type ObjectSlotId,
} from './object-control';

/** The scope of a control: its content needs no scope class of its own. */
const SCOPED = [{ provide: DOCX_EDITOR_SCOPED, useValue: true }];

/** The root of a part: the frame classes and attributes, shared by every control. @internal */
@Directive({
  host: {
    '[class]': 'frameClass()',
    '[attr.data-slot]': 'slotId()',
    '[attr.data-active]': "frameActive() ? '' : null",
    '[attr.data-disabled]': "reason() !== null ? '' : null",
    '[attr.title]': "variant() === 'compact' ? reason() : null",
    '(mousedown)': 'onFrameMousedown($event)',
  },
})
export abstract class DocxObjectFrame<K extends ObjectSlotId = ObjectSlotId> {
  abstract readonly slotId: Signal<K>;
  /** The variant the part resolved. */
  readonly variant = input.required<ObjectControlVariant>();
  /** A class name added to the root. */
  readonly className = input<string | undefined>(undefined);
  /** Replaces the slot's translated name. */
  readonly label = input<string | undefined>(undefined);

  /** @internal */
  protected readonly binding: ObjectSlotBinding<K> = injectObjectSlot(() => this.slotId());
  private readonly scope = injectOwnScopeClassName();
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly reasonId = popupId('object-reason');
  /** @internal */
  protected readonly reason = computed(() => this.binding.control.disabledReason());
  /** @internal */
  protected readonly enabled = computed(() => this.binding.control.isEnabled());
  /** @internal */
  protected readonly text = computed(() => this.label() ?? this.binding.control.label());
  /** @internal */
  protected readonly compact = computed(() => this.variant() === 'compact');
  /** The id that describes the control: the reason of a field, or null. @internal */
  protected readonly describedBy = computed(() =>
    this.reason() !== null && !this.compact() ? this.reasonId : null
  );
  /** @internal */
  protected readonly frameActive: Signal<boolean> = computed(() => false);
  /** @internal */
  protected readonly frameClass = computed(() => {
    const own = this.className();
    return `${this.scope()}docx-object-control docx-object-control--${this.variant()}${own ? ` ${own}` : ''}`;
  });

  /** @internal */
  protected onFrameMousedown(event: Event): void {
    if (this.compact()) guardToolbarMousedown(event);
  }
}

const REASON = `@if (reason() !== null && !compact()) {
    <p class="docx-chart-pane__note" [id]="reasonId">{{ reason() }}</p>
  }`;

/**
 * A color part: a trigger that names the color, and the shared grid. Content shows under the
 * control in a field, such as a note about a fill that the grid cannot show.
 *
 * @internal
 */
@Component({
  selector: 'div[docxObjectColorControl]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxChromeIconComponent,
    DocxColorPickerComponent,
    DocxColorPickerTriggerComponent,
    DocxColorPickerContentComponent,
    DocxColorPickerGridComponent,
    DocxColorPickerNoColorComponent,
    DocxColorPickerHexInputComponent,
  ],
  providers: SCOPED,
  template: `<div
      docxColorPicker
      [value]="pickValue()"
      [disabled]="!enabled()"
      (pick)="binding.apply($event)"
    >
      <span class="docx-chart-pane__label" [class.docx-editor-sr-only]="compact()" [id]="labelId">{{
        text()
      }}</span>
      <button
        docxColorPickerTrigger
        [attr.aria-labelledby]="labelId"
        [attr.aria-describedby]="describedBy()"
        [attr.title]="compact() ? text() + ': ' + summary() : null"
      >
        @if (compact()) {
          <span class="docx-object-control__icon" aria-hidden="true"
            ><svg [docxChromeIcon]="iconPaths()"></svg
          ></span>
        }
        <span class="docx-color-picker__summary docx-shape-pane__summary">{{ summary() }}</span>
      </button>
      <docx-color-picker-content [ariaLabel]="text()">
        <docx-color-picker-no-color>{{ noneLabel() }}</docx-color-picker-no-color>
        <docx-color-picker-grid />
        <label docxColorPickerHexInput></label>
      </docx-color-picker-content>
    </div>
    @if (!compact()) {
      <ng-content />
    }
    ${REASON}`,
})
export class DocxObjectColorControlComponent extends DocxObjectFrame<
  'shape.fill' | 'shape.outlineColor'
> {
  readonly slotId = input.required<'shape.fill' | 'shape.outlineColor'>();
  /** What the trigger says: the color's name, No fill, Gradient. */
  readonly summary = input.required<string>();
  readonly noneLabel = input.required<string>();
  /** Replaces the slot's icon in the compact variant. */
  readonly icon = input<readonly string[] | undefined>(undefined);

  /** @internal */
  protected readonly labelId = popupId('object-label');
  /** @internal */
  protected readonly pickValue = computed<ColorPickerValue>(() => {
    const raw = this.binding.text();
    return raw === '' ? null : (raw as ColorPick);
  });
  /** @internal */
  protected readonly iconPaths = computed(() => this.icon() ?? objectSlotIcon(this.slotId()));
}

/**
 * A list part. `other` names a value that is none of the options (mixed, custom). Content shows
 * under the list, such as a note after a change.
 *
 * @internal
 */
@Component({
  selector: 'div[docxObjectChoiceControl]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: SCOPED,
  template: `<div class="docx-chart-pane__field">
      <label class="docx-chart-pane__label" [class.docx-editor-sr-only]="compact()" [for]="id">{{
        text()
      }}</label>
      <select
        #list
        class="docx-dialog__select"
        [id]="id"
        [disabled]="!enabled()"
        [attr.aria-describedby]="describedBy()"
        (change)="choose(list.value)"
      >
        @if (!listed()) {
          <option value="" disabled selected>{{ placeholder() }}</option>
        }
        @for (option of options(); track option[0]) {
          <option [value]="option[0]" [selected]="option[0] === binding.text()">
            {{ option[1] }}
          </option>
        }
      </select>
    </div>
    <ng-content />
    ${REASON}`,
})
export class DocxObjectChoiceControlComponent extends DocxObjectFrame {
  readonly slotId = input.required<ObjectSlotId>();
  /** The values and their texts, in list order. */
  readonly options = input.required<readonly (readonly [string, string])[]>();
  readonly other = input<string | undefined>(undefined);
  /** Turns the picked option text into the slot value. Default the text itself. */
  readonly parse = input<((text: string) => unknown) | undefined>(undefined);
  /** Emits the refusal of a change, translated, or null when it applied. */
  readonly applied = output<string | null>();

  /** @internal */
  protected readonly id = popupId('object-choice');
  /** @internal */
  protected readonly listed = computed(() => {
    const value = this.binding.text();
    return this.options().some(([option]) => option === value);
  });
  /** With nothing selected, a compact list names itself, as its label is hidden. @internal */
  protected readonly placeholder = computed(() =>
    !this.enabled() && this.binding.text() === '' && this.compact()
      ? this.text()
      : (this.other() ?? '')
  );

  /** @internal */
  protected choose(text: string): void {
    const parse = this.parse();
    this.applied.emit(this.binding.apply(parse ? parse(text) : text));
  }
}

/**
 * A text part that applies on Enter or blur. Refused text stays with its reason.
 *
 * @internal
 */
@Component({
  selector: 'div[docxObjectTextControl]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChartFieldComponent],
  providers: SCOPED,
  template: `<label
      docxChartField
      [draftKey]="draftKey() ?? slotId()"
      [label]="text()"
      [visibleLabel]="compact() ? undefined : text()"
      [value]="value() ?? binding.text()"
      [numeric]="numeric()"
      [disabled]="!enabled()"
      [describedBy]="described()"
      [commit]="commit"
    ></label>
    ${REASON}`,
})
export class DocxObjectTextControlComponent extends DocxObjectFrame {
  readonly slotId = input.required<ObjectSlotId>();
  readonly numeric = input(false, { transform: booleanAttribute });
  /** The value the field shows; default the slot's value. */
  readonly value = input<string | undefined>(undefined);
  /** Keeps unsaved text while it stays the same; default the slot id. */
  readonly draftKey = input<string | undefined>(undefined);
  /** The id of more text that describes the field, such as a help note. */
  readonly helpId = input<string | undefined>(undefined);

  /** @internal */
  protected readonly described = computed(
    () => [this.describedBy(), this.helpId() ?? null].filter(Boolean).join(' ') || undefined
  );
  /** @internal */
  protected readonly commit = (typed: string): string | null => this.binding.apply(typed);
}

/**
 * A toggle part: a check box row in a field, and a pressed button in a toolbar.
 *
 * @internal
 */
@Component({
  selector: 'div[docxObjectToggleControl]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  providers: SCOPED,
  template: `@if (compact()) {
      <button
        type="button"
        class="docx-toolbar__button"
        [attr.aria-label]="text()"
        [attr.title]="text()"
        [attr.aria-pressed]="frameActive()"
        [disabled]="!enabled()"
        [attr.data-active]="frameActive() ? '' : null"
        (click)="binding.run(undefined)"
      >
        <svg [docxChromeIcon]="iconPaths()"></svg>
      </button>
    } @else {
      <label class="docx-dialog__checkbox-row">
        <input
          #box
          type="checkbox"
          [checked]="frameActive()"
          [disabled]="!enabled()"
          [attr.aria-describedby]="reason() !== null ? reasonId : null"
          (change)="binding.apply(box.checked)"
        />{{ text() }}
      </label>
    }
    ${REASON}`,
})
export class DocxObjectToggleControlComponent extends DocxObjectFrame<ObjectToggleSlotId> {
  readonly slotId = input.required<ObjectToggleSlotId>();
  /** Replaces the slot's icon in the compact variant. */
  readonly icon = input<readonly string[] | undefined>(undefined);

  /** @internal */
  protected override readonly frameActive = computed(() => this.binding.control.isActive());
  /** @internal */
  protected readonly iconPaths = computed(() => this.icon() ?? objectSlotIcon(this.slotId()));
}
