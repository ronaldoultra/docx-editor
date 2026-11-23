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
  TEXT_FORM_FORMATS,
  isHTMLElementNode,
  type TextFormFieldDialogSession,
} from '@docx-editor.dev/core/editor';
import type { TextFormFieldOptions, TextFormFieldType } from '@docx-editor.dev/core/store';
import { injectDocxEditorContext } from '../context';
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
import { DocxPartSlotDirective } from '../parts/part-slot';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from './form-control-label';

/**
 * The field options draft of a legacy text form field.
 *
 * @public
 */
export interface TextFormFieldDialogFields {
  /** The default text of the field. */
  defaultText: string;
  /** The field type: `regular`, `number`, `date`, or a type that the dialog keeps as it is. */
  type: string;
  /** The most characters that the field takes. `0` is no limit. */
  maxLength: number;
  /** The text, number, or date format. A new type clears it. */
  format: string;
  /** False locks the field in a protected form. */
  enabled: boolean;
}

/**
 * The draft state and the actions of the enclosing text form field dialog. Call it in an
 * injection context inside the dialog, such as in a component in a part template.
 *
 * @public
 */
export function injectTextFormFieldDialog(): DocxDialogState<TextFormFieldDialogFields> {
  return injectDialog<TextFormFieldDialogFields>();
}

const REGULAR_FORMAT_KEYS: Readonly<Record<string, string>> = {
  Uppercase: 'textFormField.uppercase',
  Lowercase: 'textFormField.lowercase',
  'First capital': 'textFormField.firstCapital',
  'Title case': 'textFormField.titleCase',
};

const TYPES = ['regular', 'number', 'date'] as const;

const EMPTY_FIELDS: TextFormFieldDialogFields = {
  defaultText: '',
  type: 'regular',
  maxLength: 0,
  format: '',
  enabled: true,
};

/**
 * The field options dialog of a legacy text form field (`FORMTEXT`): the default text, the
 * type, the maximum length, the format, and the enabled state, saved as one undo step. The
 * engine opens a session for it from the field's context menu row and from a double-click. The
 * editor renders this dialog for the session, unless the `textFormField` popup entry replaces it.
 *
 * The dialog closes when the session ends. Cancel, Escape, and a saved Apply end the session.
 * The focus goes back to the field, which the engine restores.
 *
 * Replace or restyle a part with `docxDialogPart` templates. The part names are `header`,
 * `title`, `body`, `footer`, `error`, `cancel`, `apply`, and `field:defaultText`, `field:type`,
 * `field:maxLength`, `field:format`, and `field:enabled`.
 *
 * @example
 * ```ts
 * providers: [provideDocxEditorPopups({ textFormField: MyFieldOptionsComponent })]
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-text-form-field-dialog',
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
              {{ label()('textFormField.title') }}
            }
          </span>
        }
      </div>
    </ng-template>

    <ng-template docxDialogDefault="field:defaultText">
      <label
        *docxPartSlot="'field:defaultText'; let content"
        docxDialogField="defaultText"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label()('textFormField.defaultText') }}</span>
          <input
            class="docx-dialog__input"
            [value]="values().defaultText"
            (input)="state.setValue('defaultText', inputValue($event))"
          />
        }
      </label>
    </ng-template>

    <ng-template docxDialogDefault="field:type">
      <label
        *docxPartSlot="'field:type'; let content"
        docxDialogField="type"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label()('textFormField.type') }}</span>
          <select class="docx-dialog__input" (change)="state.setValue('type', inputValue($event))">
            @for (type of types; track type) {
              <option [value]="type" [selected]="values().type === type">
                {{ label()('textFormField.' + type) }}
              </option>
            }
            @if (!knownType()) {
              <option [value]="values().type" disabled selected>
                {{ label()('textFormField.preservedType') }}
              </option>
            }
          </select>
        }
      </label>
    </ng-template>

    <ng-template docxDialogDefault="field:maxLength">
      <label
        *docxPartSlot="'field:maxLength'; let content"
        docxDialogField="maxLength"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label()('textFormField.maxLength') }}</span>
          <input
            class="docx-dialog__input"
            type="number"
            min="0"
            max="32767"
            step="1"
            [value]="values().maxLength"
            (input)="state.setValue('maxLength', numberValue($event))"
          />
        }
      </label>
    </ng-template>

    <ng-template docxDialogDefault="field:format">
      <label
        *docxPartSlot="'field:format'; let content"
        docxDialogField="format"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label()('textFormField.format') }}</span>
          <select
            class="docx-dialog__input"
            (change)="state.setValue('format', inputValue($event))"
          >
            @for (format of formats(); track format) {
              <option [value]="format" [selected]="values().format === format">
                {{ formatLabel(format) }}
              </option>
            }
            @if (!formats().includes(values().format)) {
              <option [value]="values().format" disabled selected>{{ values().format }}</option>
            }
          </select>
        }
      </label>
    </ng-template>

    <ng-template docxDialogDefault="field:enabled">
      <label
        *docxPartSlot="'field:enabled'; let content"
        docxDialogField="enabled"
        class="docx-dialog__row"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <span class="docx-dialog__label">{{ label()('textFormField.enabled') }}</span>
          <input
            type="checkbox"
            [checked]="values().enabled"
            (change)="state.setValue('enabled', checked($event))"
          />
        }
      </label>
    </ng-template>

    <ng-template docxDialogDefault="body" #body>
      <div *docxPartSlot="'body'; let content" data-docx-part="body" class="docx-dialog__body">
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          @for (name of fieldNames; track name) {
            <ng-container [docxDialogOutlet]="'field:' + name" />
          }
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
          <span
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
          </span>
          <button
            *docxPartSlot="'cancel'; let cancel"
            docxDialogCancel
            class="docx-dialog__button docx-dialog__cancel"
          >
            @if (cancel) {
              <ng-container [ngTemplateOutlet]="cancel" />
            } @else {
              {{ label()('common.cancel') }}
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
              {{ label()('common.apply') }}
            }
          </button>
        }
      </div>
    </ng-template>

    @if (session(); as current) {
      @if (!closed()) {
        <docx-native-dialog
          kind="textFormField"
          [label]="label()('textFormField.title')"
          [restoreFocus]="false"
          [dismissOutside]="false"
          [sessionSignal]="current.signal"
          [className]="className()"
          [styles]="styles()"
          (dismiss)="cancel()"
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
    }
  `,
})
export class DocxEditorTextFormFieldDialogComponent {
  /** The engine's field options session. `null` shows nothing. */
  readonly session = input<TextFormFieldDialogSession | null>(null);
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
  protected readonly label: Signal<DocxEditorTranslate> = injectFormControlLabel();
  /** @internal */
  protected readonly types: readonly string[] = TYPES;
  /** @internal */
  protected readonly fieldNames: readonly (keyof TextFormFieldDialogFields)[] = [
    'defaultText',
    'type',
    'maxLength',
    'format',
    'enabled',
  ];
  /** @internal */
  protected readonly values = signal<TextFormFieldDialogFields>({ ...EMPTY_FIELDS });
  /** @internal */
  protected readonly closed = signal(false);
  private readonly refused = signal(false);
  private readonly context = injectDocxEditorContext();

  /** @internal */
  protected readonly knownType: Signal<boolean> = computed(() =>
    (TYPES as readonly string[]).includes(this.values().type)
  );
  /** @internal */
  protected readonly formats: Signal<readonly string[]> = computed(
    () => TEXT_FORM_FORMATS[this.values().type as TextFormFieldType] ?? []
  );

  /** @internal */
  protected readonly state: DocxDialogState<TextFormFieldDialogFields> = {
    values: this.values.asReadonly(),
    errors: computed(() =>
      this.refused() ? { form: this.label()('textFormField.invalidOptions') } : {}
    ),
    // Asked again on each engine change: the target can go away or turn read-only.
    isEnabled: computed(() => {
      this.context?.revision();
      const session = this.session();
      return session ? untracked(() => session.canApply()) : false;
    }),
    setValue: (name, value) =>
      this.values.update((current) => ({
        ...current,
        [name]: value,
        ...(name === 'type' ? { format: '' } : {}),
      })),
    apply: () => this.apply(),
    cancel: () => this.cancel(),
  };

  private readonly parts = contentChildren(DocxDialogPartDirective);
  private readonly defaults = viewChildren(DocxDialogDefaultDirective);

  constructor() {
    const parts = inject(DocxDialogParts, { self: true });
    parts.connect(this.state as unknown as DocxDialogState<object>, this.parts);
    parts.connectDefaults(this.defaults);
    // A new session starts a fresh draft from its field.
    effect((onCleanup) => {
      const session = this.session();
      untracked(() => {
        this.refused.set(false);
        this.closed.set(false);
        if (!session) return;
        const { defaultText, type, maxLength, format, enabled } = session.field;
        this.values.set({ defaultText, type, maxLength, format, enabled });
        if (session.signal.aborted) {
          this.closed.set(true);
          return;
        }
        const abort = () => this.closed.set(true);
        session.signal.addEventListener('abort', abort, { once: true });
        onCleanup(() => session.signal.removeEventListener('abort', abort));
      });
    });
  }

  /** @internal */
  protected formatLabel(format: string): string {
    const key = REGULAR_FORMAT_KEYS[format];
    return key ? this.label()(key) : format || this.label()('textFormField.noFormat');
  }

  /** @internal */
  protected inputValue(event: Event): string {
    return (event.target as HTMLInputElement | HTMLSelectElement).value;
  }

  /** @internal */
  protected numberValue(event: Event): number {
    return Number((event.target as HTMLInputElement).value);
  }

  /** @internal */
  protected checked(event: Event): boolean {
    return (event.target as HTMLInputElement).checked;
  }

  /** @internal */
  protected cancel(): void {
    untracked(this.session)?.cancel();
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const target = event.target;
    if (event.key !== 'Enter' || event.isComposing) return;
    if (
      isHTMLElementNode(target) &&
      (target.localName === 'button' || target.localName === 'select')
    ) {
      return;
    }
    event.preventDefault();
    this.apply();
  }

  private apply(): void {
    const session = untracked(this.session);
    if (!session?.canApply()) {
      this.refused.set(true);
      return;
    }
    const { defaultText, ...options } = untracked(this.values);
    this.refused.set(!session.apply(defaultText, options as TextFormFieldOptions));
  }
}
