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
  type Signal,
} from '@angular/core';
import {
  COMPARE_DOCUMENTS_ACCEPT,
  compareDocumentsErrorKey,
  focusCompareDocumentsControl,
  type CompareDocumentsDialogSession,
  type CompareDocumentsProgress,
} from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectDocxEditorContext } from '../context';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { injectTranslation } from '../i18n';

/**
 * The Compare documents draft.
 *
 * @public
 */
export interface CompareDocumentsDialogValues {
  /** The revised document. The open document is the original. */
  readonly revised: File | null;
  /** The author name of the tracked changes that the compare writes. */
  readonly authorName: string;
  /** Whether the compare also records format changes. */
  readonly detectFormatChanges: boolean;
  /** Write the revisions without dates. Default `false`. The dialog has no control for it. */
  readonly removeDateAndTime: boolean;
}

type FocusMoment = 'busy' | 'refused' | 'unchanged';

let nextId = 0;

/**
 * The Compare documents dialog: choose another version of the open document, and the
 * differences come in as tracked changes. The engine opens a session for it from the Review
 * menu and the `openCompareDocumentsDialog` command. The editor renders this dialog for the
 * session, unless the `compareDocuments` popup entry replaces it.
 *
 * The dialog closes when the session ends. Cancel and Escape end the session, and so does a
 * compare that changes the document. A compare that finds no differences keeps the dialog open
 * and says so. While a compare runs, Cancel stops it only when the editor compares in the
 * background.
 *
 * @example
 * ```ts
 * providers: [provideDocxEditorPopups({ compareDocuments: MyCompareComponent })]
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-compare-documents-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (session(); as current) {
      @if (!closed()) {
        <docx-native-dialog
          kind="compareDocuments"
          [label]="label('title')"
          [dismissOutside]="false"
          [sessionSignal]="current.signal"
          [describedBy]="describedBy()"
          [busy]="busy()"
          [className]="dialogClass()"
          [styles]="styles()"
          (dismiss)="cancel()"
        >
          <div data-docx-part="header">
            <h2 data-docx-part="title">{{ label('title') }}</h2>
            <p [id]="id + '-description'">{{ label('description') }}</p>
            @if (originalHasTrackedChanges()) {
              <p
                [id]="id + '-tracked'"
                data-docx-part="trackedChanges"
                class="docx-compare-documents-tracked"
              >
                {{ label('trackedChangesAccepted') }}
              </p>
            }
          </div>
          <div data-docx-part="body" class="docx-compare-documents-body">
            <label data-docx-part="field" data-docx-field="revised">
              <span>{{ label('revisedFile') }}</span>
              <input
                type="file"
                [accept]="accept"
                [disabled]="busy()"
                (change)="chooseFile($event)"
              />
            </label>
            <label data-docx-part="field" data-docx-field="authorName">
              <span>{{ label('author') }}</span>
              <input
                type="text"
                autocomplete="off"
                [value]="values().authorName"
                [disabled]="busy()"
                (input)="setAuthor($event)"
              />
            </label>
            <label
              data-docx-part="field"
              data-docx-field="detectFormatChanges"
              class="docx-compare-documents-check"
            >
              <input
                type="checkbox"
                [checked]="values().detectFormatChanges"
                [disabled]="busy()"
                (change)="setDetectFormatting($event)"
              />
              {{ label('detectFormatting') }}
            </label>
          </div>
          @if (busy()) {
            <div data-docx-part="progress" aria-busy="true">
              <progress
                class="docx-compare-documents-progress"
                max="1"
                [attr.value]="progress()?.fraction ?? null"
                [attr.aria-label]="label('comparing')"
                [attr.aria-valuetext]="phaseText()"
              ></progress>
              <!-- data-docx-compare-phase is COMPARE_DOCUMENTS_PHASE_ATTRIBUTE. -->
              <span class="docx-compare-documents-phase" tabindex="-1" data-docx-compare-phase>{{
                phaseText()
              }}</span>
            </div>
          }
          <p data-docx-part="error" role="alert" class="docx-compare-documents-error">
            {{ error() ?? '' }}
          </p>
          <p data-docx-part="notice" role="status" class="docx-compare-documents-notice">
            {{ notice() ?? '' }}
          </p>
          <div data-docx-part="footer" class="docx-compare-documents-actions">
            <button
              data-docx-part="cancel"
              type="button"
              [disabled]="busy() && !cancelable()"
              (click)="cancel()"
            >
              {{ notice() ? t()('common.close') : label('cancel') }}
            </button>
            <button data-docx-part="apply" type="button" [disabled]="!enabled()" (click)="apply()">
              {{ label(busy() ? 'comparing' : 'compare') }}
            </button>
          </div>
        </docx-native-dialog>
      }
    }
  `,
})
export class DocxEditorCompareDocumentsDialogComponent {
  /** The engine's Compare documents session. `null` shows nothing. */
  readonly session = input<CompareDocumentsDialogSession | null>(null);
  /** Classes for the dialog element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles for the dialog element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);

  /** @internal */
  protected readonly id = `docx-compare-documents-${nextId++}`;
  /** @internal */
  protected readonly accept: string = COMPARE_DOCUMENTS_ACCEPT;
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly values = signal<CompareDocumentsDialogValues>({
    revised: null,
    authorName: '',
    detectFormatChanges: true,
    removeDateAndTime: false,
  });
  /** @internal */
  protected readonly closed = signal(false);
  /** @internal */
  protected readonly busy = signal(false);
  /** @internal */
  protected readonly error = signal<string | undefined>(undefined);
  /** @internal */
  protected readonly notice = signal<string | undefined>(undefined);
  /** @internal */
  protected readonly progress = signal<CompareDocumentsProgress | null>(null);
  /** @internal */
  protected readonly cancelable: Signal<boolean> = computed(
    () => this.session()?.cancelable ?? false
  );
  /** @internal */
  protected readonly originalHasTrackedChanges: Signal<boolean> = computed(
    () => this.session()?.originalHasTrackedChanges ?? false
  );
  /** @internal */
  protected readonly describedBy: Signal<string> = computed(
    () => `${this.id}-description${this.originalHasTrackedChanges() ? ` ${this.id}-tracked` : ''}`
  );
  /** @internal */
  protected readonly dialogClass: Signal<string> = computed(() =>
    ['docx-compare-documents-dialog', this.className()].filter(Boolean).join(' ')
  );
  /** @internal */
  protected readonly phaseText: Signal<string> = computed(() => {
    const step = this.progress();
    const t = this.t();
    return step
      ? t(`compareDocuments.phases.${step.phase}` as Parameters<TFunction>[0])
      : t('compareDocuments.comparing');
  });

  private readonly context = injectDocxEditorContext();
  /** The session's own state (viewing, protection, collaboration) moves with the editor. */
  private readonly canApply: Signal<boolean> = computed(() => {
    this.context?.revision();
    const session = this.session();
    return session ? untracked(() => session.canApply()) : false;
  });
  /** @internal */
  protected readonly enabled: Signal<boolean> = computed(
    () => !this.closed() && !this.busy() && this.values().revised !== null && this.canApply()
  );

  private readonly element: HTMLElement = inject(ElementRef).nativeElement;
  private readonly injector = inject(Injector);
  private running = false;

  constructor() {
    // A new session starts a new draft. The old session is cancelled.
    effect((onCleanup) => {
      const session = this.session();
      untracked(() => {
        this.closed.set(!session || session.signal.aborted);
        this.error.set(undefined);
        this.notice.set(undefined);
        this.busy.set(false);
        this.progress.set(null);
        this.running = false;
        if (!session) return;
        this.values.set({
          revised: null,
          authorName: session.defaultAuthor,
          detectFormatChanges: true,
          removeDateAndTime: false,
        });
        const abort = () => this.closed.set(true);
        session.signal.addEventListener('abort', abort, { once: true });
        onCleanup(() => {
          session.signal.removeEventListener('abort', abort);
          session.cancel();
        });
      });
    });
  }

  /** @internal */
  protected label(key: string): string {
    const t = this.t();
    return t(`compareDocuments.${key}` as Parameters<TFunction>[0]);
  }

  /** @internal */
  protected chooseFile(event: Event): void {
    this.setValue('revised', (event.target as HTMLInputElement).files?.[0] ?? null);
  }

  /** @internal */
  protected setAuthor(event: Event): void {
    this.setValue('authorName', (event.target as HTMLInputElement).value);
  }

  /** @internal */
  protected setDetectFormatting(event: Event): void {
    this.setValue('detectFormatChanges', (event.target as HTMLInputElement).checked);
  }

  /** @internal */
  protected cancel(): void {
    if (!untracked(this.busy) || untracked(this.cancelable)) untracked(this.session)?.cancel();
  }

  /** @internal */
  protected apply(): void {
    void this.compare();
  }

  private setValue<K extends keyof CompareDocumentsDialogValues>(
    name: K,
    value: CompareDocumentsDialogValues[K]
  ): void {
    this.error.set(undefined);
    this.notice.set(undefined);
    this.values.update((values) => ({ ...values, [name]: value }));
  }

  /** Compare disables itself while busy, so focus moves after the next render. */
  private focusAfterRender(moment: FocusMoment): void {
    afterNextRender(
      () => focusCompareDocumentsControl(this.element.querySelector('dialog'), moment),
      { injector: this.injector }
    );
  }

  private async compare(): Promise<void> {
    const session = untracked(this.session);
    const values = untracked(this.values);
    const file = values.revised;
    if (!session) return;
    if (!file) {
      this.error.set(this.label('fileRequired'));
      return;
    }
    // A second press while a compare runs does nothing.
    if (this.running) return;
    this.running = true;
    this.busy.set(true);
    this.focusAfterRender('busy');
    this.error.set(undefined);
    this.notice.set(undefined);
    const current = () => !session.signal.aborted && untracked(this.session) === session;
    try {
      let revised: Uint8Array;
      try {
        revised = new Uint8Array(await file.arrayBuffer());
      } catch {
        if (current()) {
          this.error.set(this.label('readFailed'));
          this.busy.set(false);
          this.focusAfterRender('refused');
        }
        return;
      }
      if (session.signal.aborted) return;
      const outcome = await session.apply(
        {
          revised,
          authorName: values.authorName,
          detectFormatChanges: values.detectFormatChanges,
          ...(values.removeDateAndTime ? { removeDateAndTime: true } : {}),
        },
        // A replaced or closed session's late steps never reach this form.
        { onProgress: (step) => current() && this.progress.set(step) }
      );
      // A replaced session owns the form now. This outcome is not its own.
      if (!current()) return;
      this.progress.set(null);
      const t = untracked(this.t);
      // With no differences the dialog stays open and says so. Nothing changed.
      if (outcome.ok) this.notice.set(t('compareDocuments.noDifferences'));
      else this.error.set(t(compareDocumentsErrorKey(outcome)));
      this.busy.set(false);
      this.focusAfterRender(outcome.ok ? 'unchanged' : 'refused');
    } finally {
      if (untracked(this.session) === session) this.running = false;
    }
  }
}
