import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectTranslation } from '../i18n';
import { injectNotePropertiesState } from './note-scope-state';

/** One choice of a select: its value and its translation key. */
interface NoteOption {
  readonly value: string;
  readonly key: string;
}

const FORMATS: readonly NoteOption[] = [
  { value: 'decimal', key: 'dialogs.footnoteProperties.formats.decimal' },
  { value: 'lowerRoman', key: 'dialogs.footnoteProperties.formats.lowerRoman' },
  { value: 'upperRoman', key: 'dialogs.footnoteProperties.formats.upperRoman' },
];

const RESTARTS: readonly NoteOption[] = [
  { value: 'continuous', key: 'dialogs.footnoteProperties.numberingOptions.continuous' },
  { value: 'eachSect', key: 'dialogs.footnoteProperties.numberingOptions.restartSection' },
  { value: 'eachPage', key: 'dialogs.footnoteProperties.numberingOptions.restartPage' },
];

const FOOTNOTE_POSITIONS: readonly NoteOption[] = [
  { value: 'pageBottom', key: 'dialogs.footnoteProperties.footnotePositions.bottomOfPage' },
  { value: 'beneathText', key: 'dialogs.footnoteProperties.footnotePositions.belowText' },
];

const ENDNOTE_POSITIONS: readonly NoteOption[] = [
  { value: 'docEnd', key: 'dialogs.footnoteProperties.endnotePositions.endOfDocument' },
  { value: 'sectEnd', key: 'dialogs.footnoteProperties.endnotePositions.endOfSection' },
];

/** The fields of one note kind in the dialog. */
interface NoteSideFields {
  readonly testId: string;
  readonly legendKey: string;
  readonly inherited: boolean;
  readonly format: WritableSignal<string>;
  readonly restart: WritableSignal<string>;
  readonly position: WritableSignal<string>;
  readonly positions: readonly NoteOption[];
  readonly positionTestId: string | null;
}

/**
 * The note properties dialog: the number format, the restart rule, and the position of
 * footnotes and endnotes, for the whole document or the caret section. It opens with the values
 * that the engine resolves, and marks a kind that the section does not set as inherited.
 * `<docx-editor-notes-chrome>` renders it. Replace it with the `noteProperties` popup registry
 * entry, which gets the same inputs.
 *
 * Apply sends one `setNoteProperties` command to `applyHandler` when the engine allows it.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-note-properties-dialog',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <div
      class="docx-note-properties"
      role="dialog"
      aria-modal="true"
      data-docx-modal=""
      data-testid="docx-notes-properties-dialog"
      style="z-index: 10000"
      [attr.aria-label]="label('dialogs.footnoteProperties.title')"
      (click)="closeHandler()()"
      (keydown)="onKeydown($event)"
    >
      <div
        #panel
        class="docx-note-properties__panel"
        tabindex="-1"
        (click)="$event.stopPropagation()"
        (mousedown)="$event.stopPropagation()"
      >
        <h2 class="docx-note-properties__title">
          {{ label('dialogs.footnoteProperties.title') }}
        </h2>
        <div class="docx-note-properties__body">
          <label class="docx-note-properties__scope">
            <span>{{ label('notes.scope') }}</span>
            <select
              class="docx-note-properties__select"
              data-testid="docx-notes-scope"
              [value]="scope()"
              (change)="scope.set(sectionOrDocument($event))"
            >
              <option value="document">{{ label('notes.scopeDocument') }}</option>
              <option value="section">{{ label('notes.scopeSection') }}</option>
            </select>
          </label>
          @for (side of sides(); track side.testId) {
            <fieldset class="docx-note-properties__section" [attr.data-testid]="side.testId">
              <legend class="docx-note-properties__legend">
                <span>{{ label(side.legendKey) }}</span>
                @if (side.inherited) {
                  <span class="docx-note-properties__badge">{{
                    label('notes.inheritedValue')
                  }}</span>
                }
              </legend>
              <div class="docx-note-properties__fields">
                <label class="docx-note-properties__field">
                  <span>{{ label('dialogs.footnoteProperties.numberFormat') }}</span>
                  <select
                    class="docx-note-properties__select"
                    [value]="side.format()"
                    (change)="side.format.set(valueOf($event))"
                  >
                    @for (option of formats; track option.value) {
                      <option [value]="option.value">{{ label(option.key) }}</option>
                    }
                  </select>
                </label>
                <label class="docx-note-properties__field">
                  <span>{{ label('dialogs.footnoteProperties.numbering') }}</span>
                  <select
                    class="docx-note-properties__select"
                    [value]="side.restart()"
                    (change)="side.restart.set(valueOf($event))"
                  >
                    @for (option of restarts; track option.value) {
                      <option [value]="option.value">{{ label(option.key) }}</option>
                    }
                  </select>
                </label>
                <label class="docx-note-properties__field">
                  <span>{{ label('dialogs.footnoteProperties.position') }}</span>
                  <select
                    class="docx-note-properties__select"
                    [attr.data-testid]="side.positionTestId"
                    [value]="side.position()"
                    (change)="side.position.set(valueOf($event))"
                  >
                    @for (option of side.positions; track option.value) {
                      <option [value]="option.value">{{ label(option.key) }}</option>
                    }
                  </select>
                </label>
              </div>
            </fieldset>
          }
        </div>
        <div class="docx-note-properties__footer">
          <button class="docx-note-properties__button" type="button" (click)="closeHandler()()">
            {{ label('common.cancel') }}
          </button>
          <button
            class="docx-note-properties__button docx-note-properties__button--primary"
            type="button"
            data-testid="docx-notes-properties-apply"
            (click)="apply()"
          >
            {{ label('common.apply') }}
          </button>
        </div>
      </div>
    </div>
  `,
})
export class DocxEditorNotePropertiesDialogComponent {
  /** Close the dialog without a change. */
  readonly closeHandler = input.required<() => void>();
  /** Run the `setNoteProperties` command that Apply builds. */
  readonly applyHandler = input.required<(command: EditorCommand) => void>();

  /** @internal */
  protected readonly formats: readonly { readonly value: string; readonly key: string }[] = FORMATS;
  /** @internal */
  protected readonly restarts: readonly { readonly value: string; readonly key: string }[] =
    RESTARTS;
  /** @internal */
  protected readonly scope = signal<'document' | 'section'>('document');

  private readonly t: Signal<TFunction> = injectTranslation().t;
  private readonly editor = injectDocxEditor();
  private readonly injector = inject(Injector);
  private readonly panel = viewChild.required<ElementRef<HTMLElement>>('panel');
  private readonly engineState = injectNotePropertiesState();
  private readonly footnoteFormat = signal('decimal');
  private readonly footnoteRestart = signal('continuous');
  private readonly footnotePosition = signal('pageBottom');
  private readonly endnoteFormat = signal('decimal');
  private readonly endnoteRestart = signal('continuous');
  private readonly endnotePosition = signal('docEnd');

  /** The footnote and endnote fields. @internal */
  protected readonly sides: Signal<
    readonly {
      readonly testId: string;
      readonly legendKey: string;
      readonly inherited: boolean;
      readonly format: WritableSignal<string>;
      readonly restart: WritableSignal<string>;
      readonly position: WritableSignal<string>;
      readonly positions: readonly { readonly value: string; readonly key: string }[];
      readonly positionTestId: string | null;
    }[]
  > = computed((): readonly NoteSideFields[] => {
    const state = this.engineState();
    // Numbering comes from the section alone. The document only gives the endnote position.
    return [
      {
        testId: 'docx-notes-footnotes',
        legendKey: 'dialogs.footnoteProperties.footnotes',
        inherited: !state?.footnote.sectionAuthored,
        format: this.footnoteFormat,
        restart: this.footnoteRestart,
        position: this.footnotePosition,
        positions: FOOTNOTE_POSITIONS,
        positionTestId: null,
      },
      {
        testId: 'docx-notes-endnotes',
        legendKey: 'dialogs.footnoteProperties.endnotes',
        inherited:
          !state?.endnote.sectionAuthored && state?.endnote.documentAuthored?.pos === undefined,
        format: this.endnoteFormat,
        restart: this.endnoteRestart,
        position: this.endnotePosition,
        positions: ENDNOTE_POSITIONS,
        positionTestId: 'docx-notes-endnote-position',
      },
    ];
  });

  constructor() {
    // The fields start from the values that the engine resolves, and follow them.
    effect(() => {
      const state = this.engineState();
      if (!state) return;
      untracked(() => {
        this.footnoteFormat.set(state.footnote.resolved.numFmt);
        this.footnoteRestart.set(state.footnote.resolved.numRestart);
        this.footnotePosition.set(state.footnote.resolved.pos);
        this.endnoteFormat.set(state.endnote.resolved.numFmt);
        this.endnoteRestart.set(state.endnote.resolved.numRestart);
        this.endnotePosition.set(state.endnote.resolved.pos);
      });
    });
    // The panel takes the focus, so Escape closes the dialog at once.
    afterNextRender(() => this.panel().nativeElement.focus({ preventScroll: true }), {
      injector: this.injector,
    });
  }

  /** @internal */
  protected label(key: string): string {
    const t = this.t();
    return t(key as Parameters<typeof t>[0]);
  }

  /** @internal */
  protected valueOf(event: Event): string {
    return (event.target as HTMLSelectElement).value;
  }

  /** @internal */
  protected sectionOrDocument(event: Event): 'document' | 'section' {
    return this.valueOf(event) === 'section' ? 'section' : 'document';
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    this.closeHandler()();
  }

  /** Build the command and hand it to `applyHandler` when the engine allows it. @internal */
  protected apply(): void {
    const editor = this.editor();
    if (!editor) return;
    const scope = this.scope();
    const command: EditorCommand = {
      type: 'setNoteProperties',
      scope,
      sectionIndex: scope === 'section' ? this.engineState()?.sectionIndex : undefined,
      footnote: {
        numFmt: this.footnoteFormat(),
        numRestart: this.footnoteRestart(),
        position: this.footnotePosition(),
      },
      endnote: {
        numFmt: this.endnoteFormat(),
        numRestart: this.endnoteRestart(),
        position: this.endnotePosition(),
      },
    };
    if (!editor.can(command).ok) return;
    this.applyHandler()(command);
  }
}
