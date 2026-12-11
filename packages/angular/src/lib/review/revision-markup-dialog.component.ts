import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  booleanAttribute,
  computed,
  contentChildren,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChildren,
  type Signal,
} from '@angular/core';
import {
  DEFAULT_REVISION_MARKUP,
  REVISION_MARKUP_COLORS,
  type ResolvedRevisionMarkup,
  type RevisionMarkupDialogSession,
  type RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditorContext } from '../context';
import {
  DocxDialogApplyDirective,
  DocxDialogCancelDirective,
  DocxDialogDefaultDirective,
  DocxDialogFieldDirective,
  DocxDialogOutletDirective,
  DocxDialogPartDirective,
  DocxDialogParts,
  DocxDialogResetDirective,
  injectDialog,
  provideDialogParts,
  type DocxDialogState,
} from '../dialog/dialog-parts';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { injectTranslation } from '../i18n';
import { DocxPartSlotDirective } from '../parts/part-slot';
import { DocxRevisionMarkupColorPickerComponent } from './revision-markup-color-picker.component';

/**
 * The draft state and the actions of the enclosing Track changes options dialog, with `reset`
 * to set the draft back to the default settings. Call it in an injection context inside the
 * dialog, such as in a component in a part template.
 *
 * @public
 */
export interface RevisionMarkupDialogState extends DocxDialogState<ResolvedRevisionMarkup> {
  /** Set the draft back to the default settings. Nothing applies until Apply. */
  reset(): void;
}

/**
 * The draft state and the actions of the enclosing Track changes options dialog.
 *
 * @public
 */
export function injectRevisionMarkupDialog(): RevisionMarkupDialogState {
  return injectDialog<ResolvedRevisionMarkup>() as RevisionMarkupDialogState;
}

const MARKS = [
  'none',
  'colorOnly',
  'bold',
  'italic',
  'underline',
  'doubleUnderline',
  'strikethrough',
  'doubleStrikethrough',
];
const DELETION_MARKS = [...MARKS, 'hidden', 'caret', 'pound'];
const LINE_MARKS = ['none', 'leftBorder', 'rightBorder', 'outsideBorder'];

type StyleKey =
  'insertions' | 'deletions' | 'changedLines' | 'movedFrom' | 'movedTo' | 'formatting';
type CellKey = 'inserted' | 'deleted' | 'merged' | 'split';

const CHOICES: Readonly<Record<StyleKey, readonly string[]>> = {
  insertions: MARKS,
  deletions: DELETION_MARKS,
  changedLines: LINE_MARKS,
  movedFrom: DELETION_MARKS,
  movedTo: MARKS,
  formatting: MARKS,
};

let nextId = 0;

/**
 * The Track changes options dialog: how insertions, deletions, changed lines, moves, table
 * cells, and format changes look for this viewer. The settings are local to the viewer and do
 * not go into the file. The engine opens a session for it from the `review.revisionMarkup`
 * toolbar control and the `openRevisionMarkupDialog` command. The editor renders this dialog for
 * the session, unless the `revisionMarkup` popup entry replaces it.
 *
 * The dialog closes when the session ends. Cancel, Escape, and an accepted Apply end the
 * session. Reset sets the draft back to the defaults and applies nothing.
 *
 * Replace or restyle a part with `docxDialogPart` templates. The part names are `header`,
 * `title`, `body`, `footer`, `error`, `reset`, `cancel`, `apply`, and `field:insertions`,
 * `field:deletions`, `field:changedLines`, `field:trackMoves`, `field:movedFrom`,
 * `field:movedTo`, `field:cells`, `field:trackFormatting`, and `field:formatting`.
 *
 * @example
 * ```ts
 * providers: [provideDocxEditorPopups({ revisionMarkup: MyMarkupOptionsComponent })]
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-revision-markup-dialog',
  imports: [
    NgTemplateOutlet,
    DocxNativeDialogComponent,
    DocxPartSlotDirective,
    DocxDialogDefaultDirective,
    DocxDialogApplyDirective,
    DocxDialogCancelDirective,
    DocxDialogResetDirective,
    DocxDialogFieldDirective,
    DocxDialogOutletDirective,
    DocxRevisionMarkupColorPickerComponent,
  ],
  providers: provideDialogParts(),
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <ng-template #styleRow let-key>
      <div class="docx-revision-markup-row">
        <span aria-hidden="true" class="docx-revision-markup-row-title">{{ label(key) }}</span>
        <label>
          <span class="docx-revision-markup-field-label">{{ label(key) }}</span>
          <select [disabled]="styleDisabled(key)" (change)="setMark(key, $event)">
            @for (choice of choices(key); track choice) {
              <option [value]="choice" [selected]="styleOf(key).mark === choice">
                {{ valueLabel()(choice) }}
              </option>
            }
          </select>
        </label>
        <docx-revision-markup-color-picker
          [label]="label(key + 'Color')"
          [value]="styleOf(key).color"
          [colors]="textColors"
          [disabled]="styleDisabled(key)"
          [translate]="valueLabel()"
          (changed)="set(key, { color: $event })"
        />
      </div>
      @if (key !== 'changedLines') {
        <div class="docx-revision-markup-background">
          <docx-revision-markup-color-picker
            [label]="label(key + 'Background')"
            [value]="styleOf(key).background ?? 'none'"
            [colors]="backgroundColors"
            [disabled]="styleDisabled(key)"
            [translate]="valueLabel()"
            (changed)="set(key, { background: $event })"
          />
        </div>
      }
    </ng-template>

    <ng-template #styleField let-key>
      <div *docxPartSlot="'field:' + key; let content" [docxDialogField]="key">
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container
            [ngTemplateOutlet]="styleRow"
            [ngTemplateOutletContext]="{ $implicit: key }"
          />
        }
      </div>
    </ng-template>

    <ng-template #checkboxField let-key>
      <div *docxPartSlot="'field:' + key; let content" [docxDialogField]="key">
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <label>
            <input
              type="checkbox"
              [checked]="flag(key)"
              [disabled]="!state.isEnabled()"
              [attr.aria-describedby]="id + '-' + key"
              (change)="setChecked(key, $event)"
            />
            {{ label(key) }}
          </label>
          <p [id]="id + '-' + key">{{ label(key + 'Note') }}</p>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="field:insertions">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'insertions' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:deletions">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'deletions' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:changedLines">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'changedLines' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:trackMoves">
      <ng-container
        [ngTemplateOutlet]="checkboxField"
        [ngTemplateOutletContext]="{ $implicit: 'trackMoves' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:movedFrom">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'movedFrom' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:movedTo">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'movedTo' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:trackFormatting">
      <ng-container
        [ngTemplateOutlet]="checkboxField"
        [ngTemplateOutletContext]="{ $implicit: 'trackFormatting' }"
      />
    </ng-template>
    <ng-template docxDialogDefault="field:formatting">
      <ng-container
        [ngTemplateOutlet]="styleField"
        [ngTemplateOutletContext]="{ $implicit: 'formatting' }"
      />
    </ng-template>

    <ng-template docxDialogDefault="field:cells">
      <fieldset
        *docxPartSlot="'field:cells'; let content"
        docxDialogField="cells"
        class="docx-revision-markup-tableCells"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <legend>{{ label('tableCells') }}</legend>
          @for (cell of cellKeys; track cell) {
            <docx-revision-markup-color-picker
              [label]="label(cell + 'Cells')"
              [value]="cellColor(cell)"
              [colors]="cellColors"
              [disabled]="!state.isEnabled()"
              [translate]="valueLabel()"
              (changed)="setCell(cell, $event)"
            />
          }
        }
      </fieldset>
    </ng-template>

    <ng-template docxDialogDefault="header" #header>
      <div
        *docxPartSlot="'header'; let content"
        data-docx-part="header"
        class="docx-dialog__header"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <h2 *docxPartSlot="'title'; let title" data-docx-part="title" class="docx-dialog__title">
            @if (title) {
              <ng-container [ngTemplateOutlet]="title" />
            } @else {
              {{ label('title') }}
            }
          </h2>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="body" #body>
      <div
        *docxPartSlot="'body'; let content"
        data-docx-part="body"
        class="docx-dialog__body docx-revision-markup-body"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <fieldset class="docx-revision-markup-markup">
            <legend>{{ label('markup') }}</legend>
            <ng-container docxDialogOutlet="field:insertions" />
            <ng-container docxDialogOutlet="field:deletions" />
            <ng-container docxDialogOutlet="field:changedLines" />
          </fieldset>
          <fieldset class="docx-revision-markup-moves">
            <legend>{{ label('moves') }}</legend>
            <ng-container docxDialogOutlet="field:trackMoves" />
            <ng-container docxDialogOutlet="field:movedFrom" />
            <ng-container docxDialogOutlet="field:movedTo" />
          </fieldset>
          <ng-container docxDialogOutlet="field:cells" />
          <fieldset class="docx-revision-markup-formatting">
            <legend>{{ label('formatting') }}</legend>
            <ng-container docxDialogOutlet="field:trackFormatting" />
            <ng-container docxDialogOutlet="field:formatting" />
          </fieldset>
          <div
            *docxPartSlot="'error'; let error"
            data-docx-part="error"
            class="docx-dialog__error"
            role="alert"
          >
            @if (error) {
              <ng-container [ngTemplateOutlet]="error" />
            } @else {
              {{ state.errors().form ?? '' }}
            }
          </div>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="footer" #footer>
      <div
        *docxPartSlot="'footer'; let content"
        data-docx-part="footer"
        class="docx-dialog__footer docx-revision-markup-actions"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <button *docxPartSlot="'reset'; let reset" docxDialogReset class="docx-dialog__button">
            @if (reset) {
              <ng-container [ngTemplateOutlet]="reset" />
            } @else {
              {{ label('reset') }}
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
              {{ label('cancel') }}
            }
          </button>
          <button
            *docxPartSlot="'apply'; let apply"
            docxDialogApply
            class="docx-dialog__button docx-dialog__apply"
          >
            @if (apply) {
              <ng-container [ngTemplateOutlet]="apply" />
            } @else {
              {{ label('ok') }}
            }
          </button>
        }
      </div>
    </ng-template>

    @if (session(); as current) {
      @if (!closed()) {
        <docx-native-dialog
          kind="revisionMarkup"
          [label]="label('title')"
          [dismissOutside]="false"
          [sessionSignal]="current.signal"
          [className]="dialogClass()"
          [styles]="styles()"
          (dismiss)="cancel()"
        >
          @if (preset()) {
            <ng-container [ngTemplateOutlet]="header" />
            <ng-container [ngTemplateOutlet]="body" />
            <ng-container [ngTemplateOutlet]="footer" />
          }
          <ng-content />
        </docx-native-dialog>
      }
    }
  `,
})
export class DocxEditorRevisionMarkupDialogComponent {
  /** The engine's Track changes options session. `null` shows nothing. */
  readonly session = input<RevisionMarkupDialogSession | null>(null);
  /** Classes for the dialog element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles for the dialog element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);
  /**
   * With `true` (the default), the dialog renders its packaged parts, the part templates in
   * their place, and the other content after them. With `false`, it renders only its content.
   */
  readonly preset = input(true, { transform: booleanAttribute });

  /** @internal */
  protected readonly id = `docx-revision-markup-${nextId++}`;
  /** @internal */
  protected readonly values = signal<ResolvedRevisionMarkup>(DEFAULT_REVISION_MARKUP);
  /** @internal */
  protected readonly closed = signal(false);
  /** @internal */
  protected readonly cellKeys: readonly string[] = ['inserted', 'deleted', 'merged', 'split'];
  /** @internal */
  protected readonly textColors: readonly string[] = [
    'byAuthor',
    'auto',
    ...REVISION_MARKUP_COLORS,
  ];
  /** @internal */
  protected readonly backgroundColors: readonly string[] = [
    'none',
    'byAuthor',
    ...REVISION_MARKUP_COLORS,
  ];
  /** @internal */
  protected readonly cellColors: readonly string[] = [
    'byAuthor',
    'none',
    ...REVISION_MARKUP_COLORS,
  ];
  /** @internal */
  protected readonly dialogClass: Signal<string> = computed(() =>
    ['docx-revision-markup-dialog', this.className()].filter(Boolean).join(' ')
  );

  private readonly translation = injectTranslation();
  /** @internal */
  protected readonly valueLabel: Signal<(value: string) => string> = computed(() => {
    const t = this.translation.t();
    return (value: string) => t(`revisionMarkup.values.${value}` as Parameters<typeof t>[0]);
  });
  private readonly refused = signal(false);
  /** Changes on each draft change, so `isEnabled` asks the session again. */
  private readonly draftRevision = signal(0);
  private readonly context = injectDocxEditorContext();

  /** @internal */
  protected readonly state: RevisionMarkupDialogState = {
    values: this.values.asReadonly(),
    errors: computed(() => {
      const t = this.translation.t();
      return this.refused() ? { form: t('dialogs.paragraph.refused') } : {};
    }),
    isEnabled: computed(() => {
      this.context?.revision();
      this.draftRevision();
      const session = this.session();
      return session && !this.closed() ? untracked(() => session.canApply()) : false;
    }),
    setValue: (name, value) =>
      untracked(this.session)?.set({ [name]: value } as RevisionMarkupOptions),
    apply: () => this.apply(),
    cancel: () => this.cancel(),
    reset: () => untracked(this.session)?.reset(),
  };

  private readonly parts = contentChildren(DocxDialogPartDirective);
  private readonly defaults = viewChildren(DocxDialogDefaultDirective);

  constructor() {
    const parts = inject(DocxDialogParts, { self: true });
    parts.connect(this.state as unknown as DocxDialogState<object>, this.parts);
    parts.connectDefaults(this.defaults);
    // A new session reads its draft and follows it. The old session is cancelled.
    effect((onCleanup) => {
      const session = this.session();
      untracked(() => {
        this.refused.set(false);
        this.closed.set(!session || session.signal.aborted);
        if (!session) return;
        const update = () => {
          this.values.set(session.get());
          this.draftRevision.update((count) => count + 1);
        };
        update();
        const unsubscribe = session.subscribe(update);
        const abort = () => this.closed.set(true);
        session.signal.addEventListener('abort', abort, { once: true });
        onCleanup(() => {
          unsubscribe();
          session.signal.removeEventListener('abort', abort);
          session.cancel();
        });
      });
    });
  }

  /** @internal */
  protected label(key: string): string {
    const t = this.translation.t();
    return t(`revisionMarkup.${key}` as Parameters<typeof t>[0]);
  }

  /** @internal */
  protected styleOf(key: string): { mark: string; color: string; background?: string } {
    return this.values()[key as StyleKey];
  }

  /** @internal */
  protected flag(key: 'trackMoves' | 'trackFormatting'): boolean {
    return this.values()[key];
  }

  /** @internal */
  protected choices(key: string): readonly string[] {
    return CHOICES[key as StyleKey];
  }

  /** @internal */
  protected styleDisabled(key: string): boolean {
    return (
      !this.state.isEnabled() ||
      ((key === 'movedFrom' || key === 'movedTo') && !this.values().trackMoves)
    );
  }

  /** @internal */
  protected set(key: string, patch: Record<string, string>): void {
    untracked(this.session)?.set({ [key]: patch } as RevisionMarkupOptions);
  }

  /** @internal */
  protected setMark(key: string, event: Event): void {
    this.set(key, { mark: (event.target as HTMLSelectElement).value });
  }

  /** @internal */
  protected setChecked(key: 'trackMoves' | 'trackFormatting', event: Event): void {
    untracked(this.session)?.set({ [key]: (event.target as HTMLInputElement).checked });
  }

  /** @internal */
  protected cellColor(key: string): string {
    return this.values().cells[key as CellKey];
  }

  /** @internal */
  protected setCell(key: string, value: string): void {
    untracked(this.session)?.set({ cells: { [key]: value } } as RevisionMarkupOptions);
  }

  /** @internal */
  protected cancel(): void {
    untracked(this.session)?.cancel();
  }

  private apply(): void {
    this.refused.set(!untracked(this.session)?.apply());
  }
}
