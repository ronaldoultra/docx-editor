import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  afterRenderEffect,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import { focusMenuItemForKey, hostWindowOf, placeContextMenu } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';

type Placement = ReturnType<typeof placeContextMenu>;

const px = (value: number): string => `${Math.round(value * 100) / 100}px`;

/**
 * The menu that a right-click on a note reference mark, or on a note that is not open, shows:
 * delete the note, convert it, convert all notes of its kind, and open the note properties.
 * `<docx-editor-notes-chrome>` renders it at the pointer. Replace it with the
 * `notesContextMenu` popup registry entry, which gets the same inputs.
 *
 * The menu stays inside the window and focuses its first row, so the arrow keys, Home, End, and
 * Escape work at once.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-notes-context-menu',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <div
      #panel
      role="menu"
      data-testid="docx-notes-menu"
      [class]="panelClass()"
      [attr.aria-label]="t()('notes.menuAriaLabel')"
      [style]="position()"
      style="z-index: 100"
      (mousedown)="guard($event)"
      (keydown)="onKeydown($event)"
    >
      <button
        type="button"
        role="menuitem"
        class="docx-hf-chrome__menu-item"
        data-testid="docx-notes-menu-delete"
        [disabled]="!deleteEnabled()"
        [attr.title]="deleteDisabledReason() ?? null"
        (click)="deleteHandler()()"
      >
        {{ t()('notes.delete') }}
      </button>
      <button
        type="button"
        role="menuitem"
        class="docx-hf-chrome__menu-item"
        data-testid="docx-notes-menu-convert"
        [disabled]="!convertEnabled()"
        [attr.title]="convertDisabledReason() ?? null"
        (click)="convertHandler()()"
      >
        {{ t()(noteKind() === 'footnote' ? 'notes.convertToEndnote' : 'notes.convertToFootnote') }}
      </button>
      <button
        type="button"
        role="menuitem"
        class="docx-hf-chrome__menu-item"
        data-testid="docx-notes-menu-convert-all"
        [disabled]="!convertAllEnabled()"
        [attr.title]="convertAllDisabledReason() ?? null"
        (click)="convertAllHandler()()"
      >
        {{
          t()(noteKind() === 'footnote' ? 'notes.convertAllFootnotes' : 'notes.convertAllEndnotes')
        }}
      </button>
      <div class="docx-hf-chrome__menu-separator" role="separator"></div>
      <button
        type="button"
        role="menuitem"
        class="docx-hf-chrome__menu-item"
        data-testid="docx-notes-menu-properties"
        (click)="openPropertiesHandler()()"
      >
        {{ t()('dialogs.footnoteProperties.title') }}
      </button>
    </div>
  `,
})
export class DocxEditorNotesContextMenuComponent {
  /** The note scope id, such as `footnote:1`. */
  readonly scopeId = input.required<string>();
  /** The kind of the note. */
  readonly noteKind = input.required<'footnote' | 'endnote'>();
  /** The note id in its notes part. */
  readonly noteId = input.required<number>();
  /** The pointer position, in viewport pixels. */
  readonly x = input.required<number>();
  /** The pointer position, in viewport pixels. */
  readonly y = input.required<number>();
  /** Delete the note. */
  readonly deleteHandler = input.required<() => void>();
  /** Convert the note to the other kind. */
  readonly convertHandler = input.required<() => void>();
  /** Convert all notes of this kind to the other kind. */
  readonly convertAllHandler = input.required<() => void>();
  /** Open the note properties. */
  readonly openPropertiesHandler = input.required<() => void>();
  /** Close the menu. */
  readonly closeHandler = input.required<() => void>();
  /** Whether the engine allows the delete now. */
  readonly deleteEnabled = input(false, { transform: booleanAttribute });
  /** Whether the engine allows the convert now. */
  readonly convertEnabled = input(false, { transform: booleanAttribute });
  /** Whether the engine allows the convert of all notes now. */
  readonly convertAllEnabled = input(false, { transform: booleanAttribute });
  /** Why the delete is disabled. */
  readonly deleteDisabledReason = input<string | undefined>(undefined);
  /** Why the convert is disabled. */
  readonly convertDisabledReason = input<string | undefined>(undefined);
  /** Why the convert of all notes is disabled. */
  readonly convertAllDisabledReason = input<string | undefined>(undefined);
  /** Extra classes for the menu. */
  readonly className = input<string | undefined>(undefined);

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  private readonly injector = inject(Injector);
  private readonly panel = viewChild.required<ElementRef<HTMLElement>>('panel');
  private readonly placement = signal<Placement | null>(null);

  /** @internal */
  protected readonly panelClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-notes-menu${extra ? ` ${extra}` : ''}`;
  });
  /** Hidden until measured, so the menu never shows at a position that it then leaves. @internal */
  protected readonly position: Signal<Readonly<Record<string, string>>> = computed(
    (): Readonly<Record<string, string>> => {
      const placed = this.placement();
      if (!placed) return { left: px(this.x()), top: px(this.y()), visibility: 'hidden' };
      return {
        left: px(placed.left),
        top: px(placed.top),
        'max-height': px(placed.maxHeight),
        visibility: 'visible',
      };
    }
  );

  constructor() {
    // Keep the menu inside the window: below the pointer, above it, or moved up.
    afterRenderEffect(() => {
      const point = { x: this.x(), y: this.y() };
      const panel = this.panel().nativeElement;
      untracked(() => {
        const { width, height } = panel.getBoundingClientRect();
        const view = hostWindowOf(panel);
        const rtl = view.getComputedStyle(panel).direction === 'rtl';
        this.placement.set(
          placeContextMenu(
            point,
            { width, height },
            { width: view.innerWidth, height: view.innerHeight },
            rtl
          )
        );
      });
    });
    // Focus the first row after the render that shows the placed menu.
    effect(() => {
      if (!this.placement()) return;
      afterNextRender(() => focusMenuItemForKey(untracked(this.panel).nativeElement, 'Home'), {
        injector: this.injector,
      });
    });
  }

  /** @internal */
  protected guard(event: Event): void {
    guardToolbarMousedown(event);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key === 'Escape') this.closeHandler()();
    else if (focusMenuItemForKey(this.panel().nativeElement, event.key)) event.preventDefault();
  }
}
