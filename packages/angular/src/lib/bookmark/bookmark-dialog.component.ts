import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  computed,
  contentChildren,
  effect,
  inject,
  signal,
  untracked,
  viewChildren,
  type Signal,
} from '@angular/core';
import type { BookmarkSummary } from '@docx-editor.dev/core/contracts/editor';
import {
  bookmarkDialogInitialName,
  bookmarkDialogNameState,
  bookmarkDialogRows,
  isHTMLElementNode,
  type BookmarkDialogNameState,
  type BookmarkSortOrder,
} from '@docx-editor.dev/core/editor';
import { injectDialogGeneration } from '../dialog/dialog-generation';
import {
  DocxDialogApplyDirective,
  DocxDialogCancelDirective,
  DocxDialogDefaultDirective,
  DocxDialogFieldDirective,
  DocxDialogPartDirective,
  DocxDialogParts,
  injectDialog,
  provideDialogParts,
  type DocxDialogState,
} from '../dialog/dialog-parts';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { DocxEditorDialogBase } from '../dialog/packaged-dialog';
import { DocxPartSlotDirective } from '../parts/part-slot';
import { injectBookmarks, type BookmarksState } from './bookmarks';

/**
 * The bookmark dialog draft.
 *
 * @public
 */
export interface BookmarkDialogFields {
  /** The name that the user typed or picked in the list. */
  name: string;
  /** The order of the list. */
  sortBy: BookmarkSortOrder;
  /** Also list the hidden bookmarks, whose names start with an underscore. */
  showHidden: boolean;
}

/**
 * The draft state and the actions of the enclosing bookmark dialog. `apply` is Add.
 *
 * @public
 */
export interface BookmarkDialogState extends DocxDialogState<BookmarkDialogFields> {
  /** The bookmarks that the list shows, in the chosen order. */
  readonly rows: Signal<readonly BookmarkSummary[]>;
  /** True when Delete can act on the typed name. */
  readonly canDelete: Signal<boolean>;
  /** True when Go To can act on the typed name. */
  readonly canGoTo: Signal<boolean>;
  /**
   * How many other places use the name of the typed bookmark. Collaborators that add one name
   * offline can leave copies. `0` for a name with one bookmark, or with no bookmark.
   */
  readonly duplicates: Signal<number>;
  /** Delete the bookmark with the typed name. */
  remove(): void;
  /** Select the bookmark with the typed name. The dialog stays open. */
  goTo(): void;
  /** Keep the first bookmark with the typed name and remove its copies. */
  keepFirst(): void;
}

/**
 * The draft state and the actions of the enclosing bookmark dialog. Call it in an injection
 * context inside the dialog, such as in a component in a part template.
 *
 * @public
 */
export function injectBookmarkDialog(): BookmarkDialogState {
  return injectDialog<BookmarkDialogFields>() as BookmarkDialogState;
}

const PROBLEM_KEYS = {
  empty: 'dialogs.bookmark.nameEmpty',
  tooLong: 'dialogs.bookmark.nameTooLong',
  invalidStart: 'dialogs.bookmark.nameInvalidStart',
  invalidCharacter: 'dialogs.bookmark.nameInvalidCharacter',
} as const;

let nextId = 0;

/**
 * The bookmark dialog: the list of bookmarks, sorted by name or location, and Add, Delete, and
 * Go To. The editor opens it from Insert > Bookmark and with Ctrl+Shift+F5 (Cmd+Shift+F5 on
 * Apple platforms). Show it yourself with an `@if` block or the `open` input, and hide it on
 * `closed`. Opened inside a bookmark, it names that bookmark.
 *
 * Replace or restyle a part with `docxDialogPart` templates. The part names are `header`,
 * `title`, `body`, `footer`, `error`, `apply` (Add), `delete`, `goto`, `keepfirst`, `cancel`,
 * and `field:name`, `field:list`, `field:sortBy`, and `field:showHidden`.
 *
 * @example
 * ```html
 * @if (bookmarksOpen()) {
 *   <docx-editor-bookmark-dialog (closed)="bookmarksOpen.set(false)" />
 * }
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-bookmark-dialog',
  imports: [
    NgTemplateOutlet,
    DocxNativeDialogComponent,
    DocxPartSlotDirective,
    DocxDialogDefaultDirective,
    DocxDialogApplyDirective,
    DocxDialogCancelDirective,
    DocxDialogFieldDirective,
  ],
  providers: provideDialogParts(),
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <ng-template docxDialogDefault="header" #header>
      <div
        *docxPartSlot="'header'; let content"
        data-docx-part="header"
        class="docx-dialog__header"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span
            *docxPartSlot="'title'; let title"
            data-docx-part="title"
            class="docx-dialog__title"
          >
            @if (title) {
              <ng-container [ngTemplateOutlet]="title" />
            } @else {
              {{ label('dialogs.bookmark.title') }}
            }
          </span>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="field:name" #name>
      <div
        *docxPartSlot="'field:name'; let content"
        docxDialogField="name"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <label class="docx-dialog__label" [attr.for]="ids.name">
            {{ label('dialogs.bookmark.name') }}
          </label>
          <input
            type="text"
            class="docx-dialog__input"
            maxlength="40"
            autocomplete="off"
            spellcheck="false"
            [id]="ids.name"
            [value]="values().name"
            [attr.aria-invalid]="problem() ? 'true' : null"
            [attr.aria-describedby]="ids.message"
            (input)="state.setValue('name', inputValue($event))"
          />
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="field:list" #list>
      <div
        *docxPartSlot="'field:list'; let content"
        docxDialogField="list"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <select
            class="docx-dialog__input docx-dialog__input--full docx-bookmark-dialog__list"
            size="8"
            [attr.aria-label]="label('dialogs.bookmark.list')"
            (change)="state.setValue('name', inputValue($event))"
            (dblclick)="goTo()"
          >
            @for (row of rows(); track row.name) {
              <option [value]="row.name" [selected]="row.name === selected()">
                {{ row.name }}
              </option>
            }
          </select>
        }
      </div>
      @if (rows().length === 0) {
        <div class="docx-dialog__hint">{{ label('dialogs.bookmark.empty') }}</div>
      }
    </ng-template>

    <ng-template docxDialogDefault="field:sortBy" #sortBy>
      <div
        *docxPartSlot="'field:sortBy'; let content"
        docxDialogField="sortBy"
        class="docx-dialog__row"
        role="radiogroup"
        [attr.aria-label]="label('dialogs.bookmark.sortBy')"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label('dialogs.bookmark.sortBy') }}</span>
          @for (order of orders; track order.value) {
            <label class="docx-dialog__checkbox-row">
              <input
                type="radio"
                [name]="ids.sort"
                [checked]="values().sortBy === order.value"
                (change)="state.setValue('sortBy', order.value)"
              />
              {{ label(order.labelKey) }}
            </label>
          }
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="field:showHidden" #showHidden>
      <div
        *docxPartSlot="'field:showHidden'; let content"
        docxDialogField="showHidden"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <label class="docx-dialog__checkbox-row">
            <input
              type="checkbox"
              [checked]="values().showHidden"
              (change)="state.setValue('showHidden', checked($event))"
            />
            {{ label('dialogs.bookmark.showHidden') }}
          </label>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="body" #body>
      <div *docxPartSlot="'body'; let content" data-docx-part="body" class="docx-dialog__body">
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container [ngTemplateOutlet]="name" />
          <ng-container [ngTemplateOutlet]="list" />
          <ng-container [ngTemplateOutlet]="sortBy" />
          <ng-container [ngTemplateOutlet]="showHidden" />
          <!-- Its own row, so that a long message never squeezes the buttons. -->
          <div class="docx-dialog__row docx-bookmark-dialog__status">
            <span
              *docxPartSlot="'error'; let error"
              data-docx-part="error"
              role="status"
              [id]="ids.message"
              [class.docx-dialog__error]="problem() || refused()"
              [class.docx-dialog__hint]="!problem() && !refused()"
            >
              @if (error) {
                <ng-container [ngTemplateOutlet]="error" />
              } @else {
                {{ message() ?? '' }}
              }
            </span>
            @if (duplicates() > 0) {
              <button
                *docxPartSlot="'keepfirst'; let keepContent"
                type="button"
                data-docx-part="keepfirst"
                class="docx-dialog__button"
                [disabled]="!bookmarks.isWritable()"
                (click)="keepFirst()"
              >
                @if (keepContent) {
                  <ng-container [ngTemplateOutlet]="keepContent" />
                } @else {
                  {{ label('dialogs.bookmark.keepFirst') }}
                }
              </button>
            }
          </div>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="footer" #footer>
      <div
        *docxPartSlot="'footer'; let content"
        data-docx-part="footer"
        class="docx-dialog__footer"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <button
            *docxPartSlot="'apply'; let apply"
            docxDialogApply
            class="docx-dialog__button docx-dialog__apply"
          >
            @if (apply) {
              <ng-container [ngTemplateOutlet]="apply" />
            } @else {
              {{ label('dialogs.bookmark.add') }}
            }
          </button>
          <button
            *docxPartSlot="'delete'; let removeContent"
            type="button"
            data-docx-part="delete"
            class="docx-dialog__button"
            [disabled]="!nameState().canDelete"
            (click)="remove()"
          >
            @if (removeContent) {
              <ng-container [ngTemplateOutlet]="removeContent" />
            } @else {
              {{ label('dialogs.bookmark.delete') }}
            }
          </button>
          <button
            *docxPartSlot="'goto'; let goContent"
            type="button"
            data-docx-part="goto"
            class="docx-dialog__button"
            [disabled]="!nameState().canGoTo"
            (click)="goTo()"
          >
            @if (goContent) {
              <ng-container [ngTemplateOutlet]="goContent" />
            } @else {
              {{ label('dialogs.bookmark.goTo') }}
            }
          </button>
          <button
            *docxPartSlot="'cancel'; let cancel"
            docxDialogCancel
            class="docx-dialog__button docx-dialog__cancel"
          >
            @if (cancel) {
              <ng-container [ngTemplateOutlet]="cancel" />
            } @else {
              {{ label(visited() ? 'common.close' : 'common.cancel') }}
            }
          </button>
        }
      </div>
    </ng-template>

    @if (open()) {
      <docx-native-dialog
        kind="bookmark"
        [label]="label('dialogs.bookmark.title')"
        [className]="className()"
        [styles]="styles()"
        (dismiss)="close()"
        (dialogKeydown)="onKeydown($event)"
      >
        @if (preset()) {
          <ng-container [ngTemplateOutlet]="header" />
          <ng-container [ngTemplateOutlet]="body" />
          <ng-container [ngTemplateOutlet]="footer" />
        }
        <ng-content />
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorBookmarkDialogComponent extends DocxEditorDialogBase {
  /** @internal */
  protected readonly ids: {
    readonly name: string;
    readonly message: string;
    readonly sort: string;
  } = (() => {
    const id = `docx-bookmark-${++nextId}`;
    return { name: `${id}-name`, message: `${id}-message`, sort: `${id}-sort` };
  })();
  /** @internal */
  protected readonly orders: readonly { value: BookmarkSortOrder; labelKey: string }[] = [
    { value: 'name', labelKey: 'dialogs.bookmark.sortName' },
    { value: 'location', labelKey: 'dialogs.bookmark.sortLocation' },
  ];
  /** @internal */
  protected readonly bookmarks: BookmarksState = injectBookmarks();
  /** @internal */
  protected readonly values = signal<BookmarkDialogFields>({
    name: '',
    sortBy: 'name',
    showHidden: false,
  });
  /** @internal */
  protected readonly refused = signal(false);
  /** After Go To the dialog has done something, so that its dismiss button reads Close. @internal */
  protected readonly visited = signal(false);
  private readonly attempted = signal(false);

  /** @internal */
  protected readonly rows: Signal<readonly BookmarkSummary[]> = computed(() =>
    bookmarkDialogRows(this.bookmarks.bookmarks(), {
      sortBy: this.values().sortBy,
      showHidden: this.values().showHidden,
    })
  );
  /** @internal */
  protected readonly nameState: Signal<BookmarkDialogNameState> = computed(() =>
    bookmarkDialogNameState(
      this.bookmarks.bookmarks(),
      this.values().name,
      this.bookmarks.isWritable()
    )
  );
  /** @internal */
  protected readonly selected: Signal<string> = computed(
    () => this.nameState().existing?.name ?? ''
  );
  /** @internal */
  protected readonly problem: Signal<BookmarkDialogNameState['problem']> = computed(() => {
    const state = this.nameState();
    // A picked existing name, such as a hidden one, is for Go To and Delete: no complaint.
    return state.problem && !state.existing && (this.attempted() || this.values().name.length > 0)
      ? state.problem
      : null;
  });
  /** @internal */
  protected readonly duplicates: Signal<number> = computed(
    () => this.nameState().existing?.duplicates ?? 0
  );
  /** @internal */
  protected readonly message: Signal<string | null> = computed(() => {
    const problem = this.problem();
    const duplicates = this.duplicates();
    const state = this.nameState();
    if (this.refused()) return this.label('dialogs.bookmark.refused');
    if (problem) return this.label(PROBLEM_KEYS[problem]);
    if (duplicates > 0) return this.label('dialogs.bookmark.duplicates', { count: duplicates });
    if (state.existing && state.canAdd) return this.label('dialogs.bookmark.nameExists');
    return null;
  });

  /** @internal */
  protected readonly state: BookmarkDialogState = {
    values: this.values.asReadonly(),
    errors: computed(() => {
      const problem = this.problem();
      if (problem) return { name: this.label(PROBLEM_KEYS[problem]) };
      return this.refused() ? { form: this.label('dialogs.bookmark.refused') } : {};
    }),
    isEnabled: computed(() => this.nameState().canAdd),
    setValue: (name, value) => {
      this.values.update((current) => ({ ...current, [name]: value }));
      this.refused.set(false);
    },
    apply: () => this.add(),
    cancel: () => this.close(),
    rows: this.rows,
    canDelete: computed(() => this.nameState().canDelete),
    canGoTo: computed(() => this.nameState().canGoTo),
    duplicates: this.duplicates,
    remove: () => this.remove(),
    goTo: () => this.goTo(),
    keepFirst: () => this.keepFirst(),
  };

  private readonly parts = contentChildren(DocxDialogPartDirective);
  private readonly defaults = viewChildren(DocxDialogDefaultDirective);
  private readonly current = injectDialogGeneration(this.open, () => this.close());

  constructor() {
    super();
    const parts = inject(DocxDialogParts, { self: true });
    parts.connect(this.state as unknown as DocxDialogState<object>, this.parts);
    parts.connectDefaults(this.defaults);
    // Each opening starts a fresh draft. Opened inside a bookmark, the dialog names it, ready
    // for Go To or Delete.
    effect(() => {
      if (!this.open()) return;
      untracked(() => {
        this.values.set({
          name: bookmarkDialogInitialName(this.bookmarks.bookmarks()),
          sortBy: 'name',
          showHidden: false,
        });
        this.refused.set(false);
        this.attempted.set(false);
        this.visited.set(false);
      });
    });
  }

  /** @internal */
  protected inputValue(event: Event): string {
    return (event.target as HTMLInputElement | HTMLSelectElement).value;
  }

  /** @internal */
  protected checked(event: Event): boolean {
    return (event.target as HTMLInputElement).checked;
  }

  /** @internal */
  protected remove(): void {
    const state = untracked(this.nameState);
    if (!state.canDelete || !state.existing) return;
    const result = this.bookmarks.remove(state.existing.name);
    this.refused.set(!result.ok);
    if (result.ok) this.values.update((current) => ({ ...current, name: '' }));
  }

  /** @internal */
  protected goTo(): void {
    const state = untracked(this.nameState);
    if (!state.canGoTo || !state.existing) return;
    const result = this.bookmarks.goTo(state.existing.name);
    this.refused.set(!result.ok);
    if (result.ok) this.visited.set(true);
  }

  /** @internal */
  protected keepFirst(): void {
    const existing = untracked(this.nameState).existing;
    if (!existing || !untracked(this.bookmarks.isWritable)) return;
    this.refused.set(!this.bookmarks.keepFirst(existing.name).ok);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const target = event.target;
    if (
      event.key !== 'Enter' ||
      event.isComposing ||
      !isHTMLElementNode(target) ||
      target.localName !== 'input' ||
      target.getAttribute('type') !== 'text'
    ) {
      return;
    }
    event.preventDefault();
    this.add();
  }

  private add(): void {
    this.attempted.set(true);
    if (!untracked(this.nameState).canAdd || !this.current()) return;
    const result = this.bookmarks.insert(untracked(this.values).name);
    this.refused.set(!result.ok);
    if (result.ok) this.close();
  }
}
