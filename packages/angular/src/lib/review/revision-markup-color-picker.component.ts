import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  output,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import { isDomNode, observeContentControlPopup } from '@docx-editor.dev/core/editor';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';

const SPECIAL = ['byAuthor', 'auto', 'none'];

/** The CSS color of a revision markup color value. @internal */
export function revisionColorToken(value: string): string {
  return value === 'auto'
    ? 'currentColor'
    : value === 'byAuthor'
      ? 'var(--doc-review-author-0)'
      : value === 'none'
        ? 'transparent'
        : `var(--doc-revision-color-${value})`;
}

let nextId = 0;

/**
 * A color field of the Track changes options dialog: a trigger with the current color, and a
 * group of the special values and the swatches. Arrow keys, Home, and End move in the group.
 * Escape, a press outside, and a choice close it, and the focus goes back to the trigger.
 *
 * @internal
 */
@Component({
  selector: 'docx-revision-markup-color-picker',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    class: 'docx-revision-color-picker',
    '(focusout)': 'onFocusout($event)',
  },
  template: `
    <span [id]="id + '-label'">{{ label() }}</span>
    <button
      #trigger
      type="button"
      class="docx-revision-color-trigger"
      [disabled]="disabled()"
      [attr.aria-labelledby]="id + '-label ' + id + '-value'"
      [attr.aria-expanded]="open()"
      [attr.aria-controls]="id + '-options'"
      (click)="toggle()"
    >
      <span
        aria-hidden="true"
        class="docx-revision-color-swatch"
        [style.background-color]="token(value())"
      ></span>
      <span [id]="id + '-value'">{{ translate()(value()) }}</span>
    </button>
    <div
      #list
      class="docx-revision-color-options"
      role="group"
      [id]="id + '-options'"
      [hidden]="!open()"
      [attr.aria-labelledby]="id + '-label'"
      (keydown)="onKeydown($event)"
    >
      <div class="docx-revision-color-special">
        @for (color of special(); track color) {
          <button
            type="button"
            class="docx-toolbar__swatch-clear"
            [disabled]="disabled()"
            [attr.data-value]="color"
            [attr.data-selected]="value() === color ? '' : null"
            [attr.aria-pressed]="value() === color"
            (click)="choose(color)"
          >
            {{ translate()(color) }}
          </button>
        }
      </div>
      <div class="docx-toolbar__swatch-grid">
        @for (color of swatches(); track color) {
          <button
            type="button"
            class="docx-toolbar__swatch"
            data-light=""
            [disabled]="disabled()"
            [style.background-color]="token(color)"
            [attr.aria-label]="translate()(color)"
            [attr.title]="translate()(color)"
            [attr.aria-pressed]="value() === color"
            [attr.data-value]="color"
            [attr.data-selected]="value() === color ? '' : null"
            (mousedown)="guard($event)"
            (click)="choose(color)"
          ></button>
        }
      </div>
    </div>
  `,
})
export class DocxRevisionMarkupColorPickerComponent {
  /** The visible label of the field. */
  readonly label = input.required<string>();
  /** The current color value. */
  readonly value = input.required<string>();
  /** The values to offer: special values first, then the named colors. */
  readonly colors = input.required<readonly string[]>();
  /** Disable the trigger and the choices. */
  readonly disabled = input(false, { transform: booleanAttribute });
  /** The label of a value. */
  readonly translate = input.required<(value: string) => string>();
  /** Emits the chosen value. */
  readonly changed = output<string>();

  /** @internal */
  protected readonly id = `docx-revision-color-${nextId++}`;
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly special: Signal<readonly string[]> = computed(() =>
    this.colors().filter((value) => SPECIAL.includes(value))
  );
  /** @internal */
  protected readonly swatches: Signal<readonly string[]> = computed(() =>
    this.colors().filter((value) => !SPECIAL.includes(value))
  );
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
  private readonly injector = inject(Injector);
  private readonly trigger = viewChild.required<ElementRef<HTMLButtonElement>>('trigger');
  private readonly list = viewChild.required<ElementRef<HTMLDivElement>>('list');

  constructor() {
    effect(() => {
      if (this.disabled()) untracked(() => this.open.set(false));
    });
    effect((onCleanup) => {
      if (!this.open()) return;
      const root = this.host.nativeElement;
      const doc = root.ownerDocument;
      const outside = (event: Event) => {
        if (isDomNode(event.target) && !root.contains(event.target)) this.open.set(false);
      };
      doc.addEventListener('pointerdown', outside, true);
      doc.addEventListener('mousedown', outside, true);
      // Observe after the render that shows the list, so the list has a size.
      let stop: (() => void) | null = null;
      const rendered = afterNextRender(
        () => {
          stop = observeContentControlPopup(
            this.list().nativeElement,
            this.trigger().nativeElement
          );
        },
        { injector: this.injector }
      );
      onCleanup(() => {
        doc.removeEventListener('pointerdown', outside, true);
        doc.removeEventListener('mousedown', outside, true);
        rendered.destroy();
        stop?.();
      });
    });
  }

  /** @internal */
  protected token(value: string): string {
    return revisionColorToken(value);
  }

  /** @internal */
  protected toggle(): void {
    const open = !this.open();
    this.open.set(open);
    if (!open) return;
    afterNextRender(
      () => {
        const list = this.list().nativeElement;
        (
          list.querySelector<HTMLButtonElement>('[data-selected]') ??
          list.querySelector<HTMLButtonElement>('button')
        )?.focus();
      },
      { injector: this.injector }
    );
  }

  /** @internal */
  protected choose(value: string): void {
    this.changed.emit(value);
    this.close();
  }

  /** @internal */
  protected onFocusout(event: FocusEvent): void {
    const next = event.relatedTarget;
    if (!isDomNode(next) || !this.host.nativeElement.contains(next)) this.open.set(false);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      this.close();
      return;
    }
    const buttons = Array.from(
      this.list().nativeElement.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')
    );
    if (!buttons.length) return;
    const current = buttons.indexOf(event.target as HTMLButtonElement);
    let next: number;
    if (event.key === 'Home') next = 0;
    else if (event.key === 'End') next = buttons.length - 1;
    else if (event.key === 'ArrowRight' || event.key === 'ArrowDown')
      next = (current + 1) % buttons.length;
    else if (event.key === 'ArrowLeft' || event.key === 'ArrowUp')
      next = (current - 1 + buttons.length) % buttons.length;
    else return;
    event.preventDefault();
    event.stopPropagation();
    buttons[next]?.focus();
  }

  private close(): void {
    this.open.set(false);
    this.trigger().nativeElement.focus();
  }
}
