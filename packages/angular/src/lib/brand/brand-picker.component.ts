import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  computed,
  inject,
  signal,
  type Signal,
} from '@angular/core';
import type { DocxBrand } from '@docx-editor.dev/core/contracts/editor';
import { runToolbarCommand } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { injectToolbarLabel } from '../toolbar/toolbar-context';
import { injectPopupDismiss } from '../toolbar/toolbar-popup';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { DocxBrandState } from './brand-state';

/** One row of the brand list: **None** has the id `null`. */
interface BrandRow {
  readonly id: string | null;
  readonly name: string;
}

/**
 * The client brand control (`design.brand`): a trigger that shows the brand of the document,
 * and a list of **None** and each brand name, as text. A choice applies the brand as one undo
 * step. With a controlled `active` in the `brand` options, a choice only emits
 * `brandActiveChange`. The control is disabled with the engine reason, as in view mode.
 *
 * @example
 * ```html
 * <div docxToolbarBrand></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxToolbarBrand]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    class: 'docx-toolbar__style docx-toolbar__brand',
    'data-slot': 'design.brand',
  },
  template: `<button
      type="button"
      class="docx-toolbar__style-trigger"
      data-testid="docx-brand-trigger"
      aria-haspopup="listbox"
      [attr.aria-expanded]="open()"
      [attr.aria-label]="text() + ': ' + current()"
      [attr.title]="command.disabledReason() ?? text()"
      [disabled]="!command.isEnabled()"
      [attr.data-disabled]="command.isEnabled() ? null : ''"
      (mousedown)="guard($event)"
      (click)="open.set(!open())"
    >
      <span>{{ current() }}</span>
    </button>
    @if (open()) {
      <div
        role="listbox"
        tabindex="0"
        [attr.aria-label]="text()"
        class="docx-toolbar__menu docx-toolbar__style-content"
      >
        @for (row of rows(); track row.id) {
          <button
            type="button"
            role="option"
            tabindex="-1"
            class="docx-toolbar__style-item"
            [attr.data-brand-id]="row.id ?? ''"
            [attr.aria-selected]="row.id === command.value()"
            [attr.data-selected]="row.id === command.value() ? '' : null"
            (mousedown)="guard($event)"
            (click)="choose(row.id)"
          >
            <span>{{ row.name }}</span>
            @if (row.id === command.value()) {
              <span class="docx-toolbar__menu-check" aria-hidden="true">✓</span>
            }
          </button>
        }
      </div>
    }`,
})
export class DocxToolbarBrandComponent {
  private readonly editor = injectDocxEditor();
  private readonly zone = inject(NgZone);
  private readonly host: HTMLElement = inject(ElementRef).nativeElement;
  private readonly brand = inject(DocxBrandState, { optional: true });

  /** @internal */
  protected readonly command: EditorCommandState = injectEditorCommand('design.brand');
  /** @internal */
  protected readonly label = injectToolbarLabel();
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;
  /** @internal */
  protected readonly text: Signal<string> = computed(() => this.label()('brand.picker.label'));
  /** @internal */
  protected readonly rows: Signal<readonly BrandRow[]> = computed(() => {
    const brands: readonly DocxBrand[] = this.brand?.options()?.brands ?? [];
    return [
      { id: null, name: this.label()('brand.picker.none') },
      ...brands.map((brand) => ({ id: brand.id, name: brand.name })),
    ];
  });
  /** @internal */
  protected readonly current: Signal<string> = computed(() => {
    const value = this.command.value();
    return this.rows().find((row) => row.id === value)?.name ?? value ?? this.rows()[0]!.name;
  });

  constructor() {
    injectPopupDismiss({
      open: this.open,
      root: () => this.host,
      kind: 'picker',
      close: () => this.open.set(false),
    });
  }

  /** @internal */
  protected choose(id: string | null): void {
    this.open.set(false);
    if (this.brand) this.brand.choose(id);
    else {
      const editor = this.editor();
      if (editor)
        this.zone.runOutsideAngular(() => runToolbarCommand(editor, 'design.brand', id ?? ''));
    }
    this.zone.runOutsideAngular(() => this.editor()?.focus());
  }
}
