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
import type { CanResult } from '@docx-editor.dev/core/contracts/editor';
import {
  initialSplitCellCounts,
  isHTMLElementNode,
  readSplitCellCounts,
  SPLIT_CELL_FALLBACK_MAX,
  type SplitCellCounts,
  type SplitCellLimits,
} from '@docx-editor.dev/core/editor';
import { localizeDisabledReason } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectDialogGeneration } from '../dialog/dialog-generation';
import {
  DocxDialogApplyDirective,
  DocxDialogCancelDirective,
  DocxDialogDefaultDirective,
  DocxDialogFieldDirective,
  DocxDialogOutletDirective,
  DocxDialogPartDirective,
  DocxDialogParts,
  injectDialog,
  provideDialogParts,
  type DocxDialogState,
} from '../dialog/dialog-parts';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { DocxEditorDialogBase } from '../dialog/packaged-dialog';
import { injectEditorState } from '../editor-state';
import { DocxPartSlotDirective } from '../parts/part-slot';

/**
 * The split cells dialog draft, as the user typed it.
 *
 * @public
 */
export interface SplitCellDialogFields {
  /** The number of columns, as typed. */
  columns: string;
  /** The number of rows, as typed. */
  rows: string;
}

/**
 * The draft state and the actions of the enclosing split cells dialog. `apply` is Split.
 *
 * @public
 */
export interface SplitCellDialogState extends DocxDialogState<SplitCellDialogFields> {
  /** The most columns and rows that the cell splits into, or `null` outside a cell that splits. */
  readonly limits: Signal<SplitCellLimits | null>;
}

/**
 * The draft state and the actions of the enclosing split cells dialog. Call it in an injection
 * context inside the dialog, such as in a component in a part template.
 *
 * @public
 */
export function injectSplitCellDialog(): SplitCellDialogState {
  return injectDialog<SplitCellDialogFields>() as SplitCellDialogState;
}

let nextId = 0;

/**
 * The split cells dialog: the number of columns and rows for the cell at the caret. The editor
 * opens it from the table context menu and from the toolbar. Show it yourself with an `@if`
 * block or the `open` input, and hide it on `closed`. Each change asks the engine if it can do
 * that split, so Split is disabled for a split that the engine refuses.
 *
 * Replace or restyle a part with `docxDialogPart` templates. The part names are `header`,
 * `title`, `body`, `footer`, `error`, `apply`, `cancel`, `field:columns`, and `field:rows`.
 *
 * @example
 * ```html
 * @if (splitOpen()) {
 *   <docx-editor-split-cell-dialog (closed)="splitOpen.set(false)" />
 * }
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-split-cell-dialog',
  imports: [
    NgTemplateOutlet,
    DocxNativeDialogComponent,
    DocxPartSlotDirective,
    DocxDialogDefaultDirective,
    DocxDialogApplyDirective,
    DocxDialogCancelDirective,
    DocxDialogFieldDirective,
    DocxDialogOutletDirective,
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
              {{ label('table.splitCell') }}
            }
          </span>
        }
      </div>
    </ng-template>

    @for (field of fields; track field.name) {
      <ng-template [docxDialogDefault]="'field:' + field.name">
        <div
          *docxPartSlot="'field:' + field.name; let content"
          [docxDialogField]="field.name"
          class="docx-dialog__row"
        >
          @if (content) {
            <ng-container [ngTemplateOutlet]="content" />
          } @else {
            <label class="docx-dialog__label" [attr.for]="ids[field.name]">
              {{ label(field.labelKey) }}
            </label>
            <input
              type="number"
              inputmode="numeric"
              class="docx-dialog__input"
              min="1"
              step="1"
              [id]="ids[field.name]"
              [attr.max]="max(field.name)"
              [value]="values()[field.name]"
              [attr.aria-invalid]="invalidField() === field.name ? 'true' : null"
              [attr.aria-describedby]="ids.message"
              (input)="state.setValue(field.name, inputValue($event))"
            />
          }
        </div>
      </ng-template>
    }

    <ng-template docxDialogDefault="body" #body>
      <div *docxPartSlot="'body'; let content" data-docx-part="body" class="docx-dialog__body">
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          @for (field of fields; track field.name) {
            <ng-container [docxDialogOutlet]="'field:' + field.name" />
          }
          <div class="docx-dialog__row">
            <span
              *docxPartSlot="'error'; let error"
              data-docx-part="error"
              role="status"
              class="docx-dialog__error"
              [id]="ids.message"
            >
              @if (error) {
                <ng-container [ngTemplateOutlet]="error" />
              } @else {
                {{ message() ?? '' }}
              }
            </span>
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
              {{ label('dialogs.splitCell.submit') }}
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
              {{ label('common.cancel') }}
            }
          </button>
        }
      </div>
    </ng-template>

    @if (open()) {
      <docx-native-dialog
        kind="splitCell"
        [label]="label('table.splitCell')"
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
export class DocxEditorSplitCellDialogComponent extends DocxEditorDialogBase {
  /** @internal */
  protected readonly fields: readonly {
    readonly name: keyof SplitCellDialogFields;
    readonly labelKey: string;
  }[] = [
    { name: 'columns', labelKey: 'dialogs.splitCell.columns' },
    { name: 'rows', labelKey: 'dialogs.splitCell.rows' },
  ];
  /** @internal */
  protected readonly ids: Readonly<Record<'columns' | 'rows' | 'message', string>> = (() => {
    const id = `docx-split-cell-${++nextId}`;
    return { columns: `${id}-columns`, rows: `${id}-rows`, message: `${id}-message` };
  })();
  /** @internal */
  protected readonly values = signal<SplitCellDialogFields>({ columns: '2', rows: '1' });
  private readonly limits = signal<SplitCellLimits | null>(null);
  private readonly refusal = signal<string | null>(null);
  private readonly editor = injectDocxEditor();
  // Asked again on each engine change, so that a peer's edit that makes the split impossible
  // disables Split instead of leaving a press that the engine refuses.
  private readonly revision = injectEditorState((snapshot) => snapshot);

  private readonly read: Signal<SplitCellCounts> = computed(() =>
    readSplitCellCounts(this.values().columns, this.values().rows, this.limits())
  );
  private readonly verdict: Signal<CanResult | null> = computed(() => {
    this.revision();
    const editor = this.editor();
    const counts = this.read().counts;
    return editor && counts ? untracked(() => editor.can({ type: 'splitCell', ...counts })) : null;
  });
  private readonly canSplit = computed(() => this.verdict()?.ok === true);

  /** @internal */
  protected readonly invalidField: Signal<keyof SplitCellDialogFields | null> = computed(() => {
    const problem = this.read().problem;
    return problem?.kind === 'range' ? problem.field : null;
  });
  /** @internal */
  protected readonly message: Signal<string | null> = computed(() => {
    const refusal = this.refusal();
    if (refusal) return refusal;
    const problem = this.read().problem;
    if (problem?.kind === 'range')
      return this.label('dialogs.splitCell.range', { max: problem.max });
    if (problem?.kind === 'oneCell') return this.label('dialogs.splitCell.oneCell');
    const verdict = this.verdict();
    return verdict && !verdict.ok ? this.localize(verdict.reason) : null;
  });

  /** @internal */
  protected readonly state: SplitCellDialogState = {
    values: this.values.asReadonly(),
    errors: computed(() => {
      const message = this.message();
      return message ? { form: message } : {};
    }),
    isEnabled: this.canSplit,
    setValue: (name, value) => {
      this.values.update((current) => ({ ...current, [name]: value }));
      this.refusal.set(null);
    },
    apply: () => this.split(),
    cancel: () => this.close(),
    limits: this.limits.asReadonly(),
  };

  private readonly parts = contentChildren(DocxDialogPartDirective);
  private readonly defaults = viewChildren(DocxDialogDefaultDirective);
  private readonly current = injectDialogGeneration(this.open, () => this.close());

  constructor() {
    super();
    const parts = inject(DocxDialogParts, { self: true });
    parts.connect(this.state as unknown as DocxDialogState<object>, this.parts);
    parts.connectDefaults(this.defaults);
    // Read once for each opening: the dialog is modal, so the cell at the caret stays put. The
    // first split that the engine does is the draft: two columns, else two rows, else the
    // merged rows.
    effect(() => {
      const open = this.open();
      const editor = this.editor();
      if (!open) return;
      untracked(() => {
        const limits = editor?.query({ type: 'splitCellConfig' }) ?? null;
        const initial = initialSplitCellCounts(limits, (command) =>
          editor ? editor.can(command) : { ok: false, code: 'unsupported', reason: '' }
        );
        this.limits.set(limits);
        this.values.set({ columns: initial.columns, rows: initial.rows });
        this.refusal.set(null);
      });
    });
  }

  /** @internal */
  protected max(field: keyof SplitCellDialogFields): number {
    const limits = this.limits();
    return (field === 'columns' ? limits?.maxCols : limits?.maxRows) ?? SPLIT_CELL_FALLBACK_MAX;
  }

  /** @internal */
  protected inputValue(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const target = event.target;
    if (
      event.key !== 'Enter' ||
      event.isComposing ||
      // Safari ends a composition with a keydown that reads 229, not the code of Enter.
      event.keyCode === 229 ||
      !isHTMLElementNode(target) ||
      target.localName !== 'input'
    ) {
      return;
    }
    event.preventDefault();
    this.split();
  }

  private localize(reason: string | null | undefined): string | null {
    return localizeDisabledReason(reason ?? null, (key, params) =>
      this.label(key as string, params as Record<string, string | number> | undefined)
    );
  }

  private split(): void {
    const counts = untracked(this.read).counts;
    const editor = untracked(this.editor);
    if (!untracked(this.canSplit) || !counts || !editor) return;
    if (!this.current()) return;
    const result = editor.exec({ type: 'splitCell', rows: counts.rows, cols: counts.cols });
    if (result.ok) this.close();
    else this.refusal.set(this.localize(result.reason));
  }
}
