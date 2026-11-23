// The color picker compound: the one color control of the shape and chart parts, as parts a
// host can place anywhere. `div[docxColorPicker]` holds the value and the open state,
// `button[docxColorPickerTrigger]` opens the grid, `docx-color-picker-content` is the grid (No
// color, the theme colors with their tints and shades, the standard colors, and a hex field),
// and the swatch, no-color, and hex parts build it. The grid focuses the current color, the
// arrow keys move in it, Escape closes it, and the focus goes back to the trigger. The Vue twin
// is `packages/vue/src/editor/color/ColorPicker.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  afterNextRender,
  booleanAttribute,
  computed,
  effect,
  inject,
  Injector,
  input,
  output,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  colorPickerGrid,
  colorPickFromHexText,
  colorPickHex,
  colorPickIsCurrent,
  colorPickLabel,
  documentThemeHexes,
  focusColorSwatch,
  hostDocumentOf,
  isDomNode,
  moveColorSwatchFocus,
  type ColorPick,
} from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectOwnScopeClassName } from '../color-mode';
import { DOCX_EDITOR_SCOPED, injectDocxEditor } from '../context';
import { injectTranslation } from '../i18n';
import { popupId } from '../toolbar/toolbar-popup';

/** The value of a picker: a pick, `none` for No color, or null when the target is mixed. @public */
export type ColorPickerValue = ColorPick | 'none' | null;

/** The first button of the grid: `none` (No color), `auto` (Automatic), or false for none. @public */
export type ColorPickerNoColorKind = 'none' | 'auto' | false;

/**
 * The root of a color picker. It holds the value and the open state, and its parts read them.
 * Set `[open]` and listen to `(openChange)` for a controlled picker.
 *
 * @example
 * ```html
 * <div docxColorPicker [value]="fill.value()" (pick)="fill.execute($event)">
 *   <button docxColorPickerTrigger aria-label="Fill"></button>
 *   <docx-color-picker-content />
 * </div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxColorPicker]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  host: {
    '[class]': 'hostClass()',
    '[attr.data-open]': "isOpen() ? 'true' : null",
  },
  template: '<ng-content />',
})
export class DocxColorPickerComponent {
  /** The current pick, `none` for No color, or null when the target shows several colors. */
  readonly value = input<ColorPickerValue>(null);
  /** `none` (No color, the default), `auto` (Automatic), or false for no such button. */
  readonly noColor = input<ColorPickerNoColorKind>('none');
  /** The color that Automatic paints, `#RRGGBB`. */
  readonly automaticHex = input<string | undefined>(undefined);
  /** The theme colors, `RRGGBB` in slot order; default the document's. */
  readonly themeHexes = input<readonly string[] | undefined>(undefined);
  readonly disabled = input(false, { transform: booleanAttribute });
  /** The open state, for a controlled picker. */
  readonly open = input<boolean | undefined>(undefined);
  /** Emits the open state that the picker asks for. */
  readonly openChange = output<boolean>();
  /** Emits the picked color, or `none` (or `auto`) for the first button of the grid. */
  readonly pick = output<ColorPick | 'none'>();

  private readonly editor = injectDocxEditor();
  private readonly scope = injectOwnScopeClassName();
  private readonly openState = signal(false);
  private readonly t: Signal<TFunction> = injectTranslation().t;

  /** The trigger button, which a trigger part registers. @internal */
  readonly trigger = signal<HTMLButtonElement | null>(null);
  /** The id of the grid. @internal */
  readonly contentId = popupId('color-picker');
  /** @internal */
  readonly isOpen = computed(() => (this.open() ?? this.openState()) && !this.disabled());
  /** The theme colors in force. @internal */
  readonly hexes: Signal<readonly string[]> = computed(
    () => this.themeHexes() ?? documentThemeHexes(this.editor()?.getDocumentThemeColors()),
    { equal: (a, b) => a.join(',') === b.join(',') }
  );
  /** @internal */
  protected readonly hostClass = computed(
    () => `${this.scope()}docx-color-picker docx-chart-pane__color docx-shape-pane__color`
  );

  /** Ask for an open state. @internal */
  setOpen(next: boolean): void {
    if (untracked(this.open) === undefined) this.openState.set(next);
    this.openChange.emit(next);
  }

  /** Close the grid, give the focus back to the trigger, and emit the pick. @internal */
  choose(next: ColorPick | 'none'): void {
    this.setOpen(false);
    untracked(this.trigger)?.focus();
    this.pick.emit(next);
  }

  /** The translated name of a pick. @internal */
  label(pick: ColorPick): string {
    const t = this.t();
    return colorPickLabel(pick, (key, params) => t(key as TranslationKey, params));
  }

  /** The paint of the value, `#RRGGBB`, or null for No color or a mixed target. @internal */
  valueHex(): string | null {
    const value = this.value();
    if (value === null || value === 'none') return null;
    return colorPickHex(value, this.hexes(), this.automaticHex());
  }
}

/**
 * The button that opens the grid. It shows a chip of the current color, then its content. Set
 * `aria-label` or `title` on the button.
 *
 * @public
 */
@Component({
  selector: 'button[docxColorPickerTrigger]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    type: 'button',
    class: 'docx-color-picker__trigger docx-shape-pane__color-button',
    'aria-haspopup': 'true',
    '[attr.aria-expanded]': 'picker.isOpen()',
    '[attr.aria-controls]': 'picker.isOpen() ? picker.contentId : null',
    '[disabled]': 'picker.disabled()',
    '[attr.data-color]': "picker.valueHex() ?? ''",
    '(click)': 'toggle($event)',
  },
  template: `<span
      class="docx-color-picker__chip docx-shape-pane__chip"
      aria-hidden="true"
      [attr.data-none]="picker.valueHex() ? 'false' : 'true'"
      [style.background]="picker.valueHex()"
    ></span
    ><ng-content />`,
})
export class DocxColorPickerTriggerComponent {
  /** @internal */
  protected readonly picker = inject(DocxColorPickerComponent);

  constructor() {
    this.picker.trigger.set(inject(ElementRef).nativeElement);
  }

  /** @internal */
  protected toggle(event: MouseEvent): void {
    if (!event.defaultPrevented) this.picker.setOpen(!this.picker.isOpen());
  }
}

/**
 * One swatch of the grid. It carries `aria-pressed` for the current pick.
 *
 * @public
 */
@Component({
  selector: 'button[docxColorPickerSwatch]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    type: 'button',
    class: 'docx-color-picker__swatch docx-chart-pane__swatch',
    'data-color-swatch': '',
    '[attr.data-pick]': 'docxColorPickerSwatch()',
    '[attr.aria-label]': 'name()',
    '[attr.title]': 'name()',
    '[attr.aria-pressed]': 'current()',
    '[style.background]': 'paint()',
    '(click)': 'picker.choose(docxColorPickerSwatch())',
  },
  template: '',
})
export class DocxColorPickerSwatchComponent {
  /** The pick of the swatch. */
  readonly docxColorPickerSwatch = input.required<ColorPick>();
  /** The paint, `#RRGGBB`; default the paint of the pick in the document's theme. */
  readonly hex = input<string | undefined>(undefined);

  /** @internal */
  protected readonly picker = inject(DocxColorPickerComponent);
  /** @internal */
  protected readonly name = computed(() => this.picker.label(this.docxColorPickerSwatch()));
  /** @internal */
  protected readonly current = computed(() => {
    const value = this.picker.value();
    return (
      value !== null && value !== 'none' && colorPickIsCurrent(this.docxColorPickerSwatch(), value)
    );
  });
  /** @internal */
  protected readonly paint = computed(
    () => this.hex() ?? colorPickHex(this.docxColorPickerSwatch(), this.picker.hexes())
  );
}

/**
 * The first button of the grid: No color, or Automatic. It renders nothing when the picker has
 * no such button. Content replaces the button text.
 *
 * @public
 */
@Component({
  selector: 'docx-color-picker-no-color',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `@if (picker.noColor() !== false) {
    <button
      type="button"
      class="docx-color-picker__none docx-chart-pane__grid-auto"
      data-color-none=""
      [attr.aria-pressed]="pressed()"
      (click)="picker.choose(picker.noColor() === 'auto' ? 'auto' : 'none')"
    >
      <ng-content>{{ text() }}</ng-content>
    </button>
  }`,
})
export class DocxColorPickerNoColorComponent {
  /** @internal */
  protected readonly picker = inject(DocxColorPickerComponent);
  private readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly pressed = computed(() =>
    this.picker.noColor() === 'auto'
      ? this.picker.value() === 'auto'
      : this.picker.value() === 'none'
  );
  /** @internal */
  protected readonly text = computed(() =>
    this.t()(this.picker.noColor() === 'auto' ? 'colorPicker.automatic' : 'colorPicker.noColor')
  );
}

/**
 * A hex field: `#RRGGBB` applies on Enter, and other text stays with its reason.
 *
 * @public
 */
@Component({
  selector: 'label[docxColorPickerHexInput]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-color-picker__hex' },
  template: `<span class="docx-chart-pane__grid-title">{{ t()('colorPicker.hexColor') }}</span>
    <input
      #field
      class="docx-dialog__input"
      maxlength="7"
      spellcheck="false"
      placeholder="#RRGGBB"
      [value]="draft()"
      [attr.aria-invalid]="error()"
      [attr.aria-describedby]="error() ? errorId : null"
      (input)="onInput(field.value)"
      (keydown)="onKeydown($event)"
    />
    @if (error()) {
      <span class="docx-chart-pane__error" [id]="errorId">{{ t()('colorPicker.invalidHex') }}</span>
    }`,
})
export class DocxColorPickerHexInputComponent {
  private readonly picker = inject(DocxColorPickerComponent);
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly errorId = popupId('color-picker-hex-error');
  /** @internal */
  protected readonly draft = signal('');
  /** @internal */
  protected readonly error = signal(false);

  /** @internal */
  protected onInput(text: string): void {
    this.draft.set(text);
    this.error.set(false);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    event.stopPropagation();
    const pick = colorPickFromHexText(this.draft());
    if (!pick) {
      this.error.set(true);
      return;
    }
    this.error.set(false);
    this.draft.set('');
    this.picker.choose(pick);
  }
}

/**
 * The default grid: the theme colors with their tints and shades, then the standard colors.
 *
 * @public
 */
@Component({
  selector: 'docx-color-picker-grid',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxColorPickerSwatchComponent],
  host: { style: 'display: contents' },
  template: `<span class="docx-chart-pane__grid-title">{{ t()('colorPicker.themeColors') }}</span>
    <div class="docx-chart-pane__swatches">
      @for (swatch of grid().theme; track swatch.pick) {
        <button [docxColorPickerSwatch]="swatch.pick" [hex]="swatch.hex"></button>
      }
    </div>
    <span class="docx-chart-pane__grid-title">{{ t()('colorPicker.standardColors') }}</span>
    <div class="docx-chart-pane__swatches">
      @for (swatch of grid().standard; track swatch.pick) {
        <button [docxColorPickerSwatch]="swatch.pick" [hex]="swatch.hex"></button>
      }
    </div>`,
})
export class DocxColorPickerGridComponent {
  private readonly picker = inject(DocxColorPickerComponent);
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly grid = computed(() => {
    const grid = colorPickerGrid(this.picker.hexes());
    return { theme: grid.theme.flat(), standard: grid.standard };
  });
}

/**
 * The grid popover. It renders only while the picker is open, and moves the focus into the grid
 * when it opens. Without content, it shows No color, the grid, and the hex field.
 *
 * @public
 */
@Component({
  selector: 'docx-color-picker-content',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxColorPickerNoColorComponent,
    DocxColorPickerGridComponent,
    DocxColorPickerHexInputComponent,
  ],
  host: { style: 'display: contents' },
  template: `@if (picker.isOpen()) {
    <div
      #panel
      role="group"
      [id]="picker.contentId"
      [class]="panelClass()"
      [attr.aria-label]="ariaLabel() ?? null"
      (keydown)="onKeydown($event)"
    >
      <ng-content>
        <docx-color-picker-no-color />
        <docx-color-picker-grid />
        @if (hexInput()) {
          <label docxColorPickerHexInput></label>
        }
      </ng-content>
    </div>
  }`,
})
export class DocxColorPickerContentComponent {
  /** Whether the default content shows the hex field. Default true. */
  readonly hexInput = input(true, { transform: booleanAttribute });
  /** Renders the grid in place, inside a popup the host already owns. */
  readonly inline = input(false, { transform: booleanAttribute });
  /** The accessible name of the grid. */
  readonly ariaLabel = input<string | undefined>(undefined);

  /** @internal */
  protected readonly picker = inject(DocxColorPickerComponent);
  private readonly panel = viewChild<ElementRef<HTMLDivElement>>('panel');
  /** @internal */
  protected readonly panelClass = computed(
    () =>
      `docx-color-picker__content${this.inline() ? ' docx-color-picker__content--inline' : ' docx-chart-pane__grid'}`
  );

  constructor() {
    const injector = inject(Injector);
    // Only when the grid opens: a later render keeps the focus where the user put it.
    effect((onCleanup) => {
      if (!this.picker.isOpen()) return;
      const ref = afterNextRender(() => focusColorSwatch(this.panel()?.nativeElement ?? null), {
        injector,
      });
      onCleanup(() => ref.destroy());
    });
    // A press outside the grid and the trigger closes it.
    effect((onCleanup) => {
      if (!this.picker.isOpen()) return;
      const trigger = untracked(this.picker.trigger);
      const doc = hostDocumentOf(trigger);
      const away = (event: PointerEvent): void => {
        const target = event.target;
        if (!isDomNode(target)) return;
        const panel = this.panel()?.nativeElement;
        if (!panel?.contains(target) && !this.picker.trigger()?.contains(target)) {
          this.picker.setOpen(false);
        }
      };
      doc.addEventListener('pointerdown', away, true);
      onCleanup(() => doc.removeEventListener('pointerdown', away, true));
    });
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.defaultPrevented) return;
    if (moveColorSwatchFocus(this.panel()?.nativeElement ?? null, event.key)) {
      event.preventDefault();
      return;
    }
    if (event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    this.picker.setOpen(false);
    untracked(this.picker.trigger)?.focus();
  }
}

/** Every part of the color picker, for a standalone component's `imports`. @public */
export const DOCX_COLOR_PICKER = [
  DocxColorPickerComponent,
  DocxColorPickerTriggerComponent,
  DocxColorPickerContentComponent,
  DocxColorPickerGridComponent,
  DocxColorPickerSwatchComponent,
  DocxColorPickerNoColorComponent,
  DocxColorPickerHexInputComponent,
] as const;
