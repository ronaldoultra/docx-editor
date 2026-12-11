// `<docx-editor-keywords>`: the keywords pane. The engine holds whether it is open (the
// `toggleKeywordsPane` command of the `insert.keywords` control), and this component paints it.
// While it exists, it registers with `setKeywordsPaneChrome`, which enables the control.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  computed,
  effect,
  inject,
  input,
  linkedSignal,
  numberAttribute,
  output,
  signal,
  untracked,
  type InputSignal,
  type InputSignalWithTransform,
  type OutputEmitterRef,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectScopeClassName } from '../color-mode';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectChromeDir, type DocxEditorDirection } from '../i18n';
import { publishViewportSize } from '../navigation/navigation-keys';
import { injectNavigationLayout } from '../navigation/navigation-layout';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import type {
  DocxKeywordApplied,
  DocxKeywordOptions,
  DocxKeywordReplaceOutcome,
  DocxKeywordValues,
} from './keyword-replace';
import type { DocxKeywordRestoreOutcome } from './keyword-restore';
import type { DocxKeywordKey } from './keywords-pane-options';
import { DocxKeywordsPanelComponent, type DocxKeywordValueEdit } from './keywords-panel.component';
import { KEYWORDS_PANE_STYLES } from './keywords-pane.styles';

/** The default width of the keywords pane, in px. @public */
export const KEYWORDS_PANE_WIDTH = 300;

const NO_KEYS: readonly DocxKeywordKey[] = Object.freeze([]);

/** The value draft: the values, and the keys that the user changed since the last input. */
interface ValueDraft {
  readonly values: ReadonlyMap<string, string>;
  readonly edited: ReadonlySet<string>;
}

/** The host values as a map. Only own string properties of an object count. */
function valueMap(values: DocxKeywordValues | undefined): Map<string, string> {
  const map = new Map<string, string>();
  if (!values) return map;
  if (typeof (values as ReadonlyMap<string, string>).get === 'function') {
    for (const [key, value] of values as ReadonlyMap<string, string>)
      if (typeof value === 'string') map.set(key, value);
    return map;
  }
  const record = values as Readonly<Record<string, string>>;
  for (const key of Object.keys(record)) {
    const value = record[key];
    if (typeof value === 'string') map.set(key, value);
  }
  return map;
}

/**
 * The keywords pane: it lists the placeholders of the document, such as `{{ person }}`, and the
 * keys that the host knows, with a value field for each. It inserts placeholders at the caret,
 * goes to them, marks them on the pages, and replaces them with the values in one undo step.
 *
 * The Insert > Keywords control and the Keywords toolbar button open and close it. Place it in
 * `<docx-editor-viewport>` of a composed editor; `<docx-editor>` renders it for you.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-keywords [keys]="keys" [values]="{ person: 'João' }" />
 *   <docx-editor-content />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-keywords',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxKeywordsPanelComponent],
  styles: KEYWORDS_PANE_STYLES,
  host: {
    class: 'docx-keywords',
    'data-testid': 'docx-keywords',
    '[class.docx-editor]': "scope() !== ''",
    '[class.dark]': "scope().includes('dark')",
    '[attr.dir]': 'chromeDir() ?? null',
    '[attr.data-side]': 'side()',
    '[attr.data-open]': "isOpen() ? 'true' : 'false'",
    '[style.--docx-keywords-width]': "width() + 'px'",
  },
  template: `
    @if (isOpen()) {
      <docx-keywords-panel
        [hostKeys]="keys() ?? noKeys"
        [insertKeys]="insertKeys()"
        [values]="draft().values"
        [highlight]="highlight()"
        [options]="options()"
        [label]="label()"
        [heading]="heading()"
        [applied]="applied"
        (valueChange)="setValue($event)"
        (highlightChange)="highlight.set($event)"
        (replaced)="replace.emit($event)"
        (restored)="restore.emit($event)"
        (closeRequest)="requestOpen(false)"
      />
    }
  `,
})
export class DocxEditorKeywordsComponent {
  /** The keys that the host knows, in the order the pane lists them. */
  readonly keys: InputSignal<readonly DocxKeywordKey[] | undefined> = input<
    readonly DocxKeywordKey[] | undefined
  >(undefined);
  /**
   * The values that fill the value fields. A new object replaces the fields that the user did
   * not change since the last one.
   */
  readonly values: InputSignal<DocxKeywordValues | undefined> = input<
    DocxKeywordValues | undefined
  >(undefined);
  /** The keys of the insert buttons. Defaults to every key that the pane lists. */
  readonly insertKeys: InputSignal<readonly string[] | undefined> = input<
    readonly string[] | undefined
  >(undefined);
  /** The open state. Bind it to control the pane: a request then only emits `openChange`. */
  readonly open: InputSignal<boolean | undefined> = input<boolean | undefined>(undefined);
  /** Open an uncontrolled pane once, after the editor starts. */
  readonly defaultOpen: InputSignal<boolean | undefined> = input<boolean | undefined>(undefined);
  /** Which inline edge of the viewport the pane docks to. Defaults to `'end'`. */
  readonly side: InputSignal<'start' | 'end'> = input<'start' | 'end'>('end');
  /** The width of the pane, in px. Defaults to `KEYWORDS_PANE_WIDTH`. */
  readonly paneWidth: InputSignalWithTransform<number | undefined, unknown> = input<
    number | undefined,
    unknown
  >(undefined, {
    transform: (value: unknown) =>
      value === undefined || value === null ? undefined : numberAttribute(value),
  });
  /** The pane title. Defaults to the translated `keywords.title`. */
  readonly title: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** A label translator. Falls back to the root translator and the active catalog. */
  readonly t: InputSignal<DocxEditorTranslate | undefined> = input<DocxEditorTranslate | undefined>(
    undefined
  );
  /** The delimiters and key matching of the placeholders. */
  readonly options: InputSignal<DocxKeywordOptions | undefined> = input<
    DocxKeywordOptions | undefined
  >(undefined);

  /** The pane asks to open (`true`) or to close (`false`). */
  readonly openChange: OutputEmitterRef<boolean> = output<boolean>();
  /** Emits the full value map after each edit of a value field. */
  readonly valuesChange: OutputEmitterRef<ReadonlyMap<string, string>> =
    output<ReadonlyMap<string, string>>();
  /** Emits the outcome of each replace action. */
  readonly replace: OutputEmitterRef<DocxKeywordReplaceOutcome> =
    output<DocxKeywordReplaceOutcome>();
  /**
   * Emits the outcome of each restore action. After a replacement, the replace button becomes
   * **Restore keywords**, which puts the placeholders back over their values.
   */
  readonly restore: OutputEmitterRef<DocxKeywordRestoreOutcome> =
    output<DocxKeywordRestoreOutcome>();

  private readonly zone = inject(NgZone);
  private readonly element: HTMLElement = inject(ElementRef).nativeElement;
  private readonly editor = injectDocxEditor();
  private readonly rootLabel = injectFormControlLabel();
  /** The engine's open flag. */
  private readonly engineOpen = injectEditorState((snapshot) => snapshot.showKeywordsPane === true);
  /** Whether a document is loading. */
  private readonly loading = injectEditorState((snapshot) => snapshot.isLoading);
  /** The editor that this pane registered with, once it did. */
  private readonly registered = signal<DocxEditorInstance | null>(null);

  /** @internal */
  protected readonly noKeys: readonly DocxKeywordKey[] = NO_KEYS;
  /** @internal */
  protected readonly scope: Signal<'' | 'docx-editor ' | 'docx-editor dark '> =
    injectScopeClassName();
  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
  /** The pane's `t`, else the root's `translate`, else the catalog. @internal */
  protected readonly label: Signal<DocxEditorTranslate> = computed(
    () => this.t() ?? this.rootLabel()
  );
  /** @internal */
  protected readonly heading: Signal<string> = computed(
    () => this.title() ?? this.label()('keywords.title')
  );
  /** @internal */
  protected readonly width: Signal<number> = computed(
    () => this.paneWidth() ?? KEYWORDS_PANE_WIDTH
  );
  /**
   * The record of the last replacement. The pane holds it, so a close and a reopen keep the
   * **Restore keywords** state. @internal
   */
  protected readonly applied: WritableSignal<readonly DocxKeywordApplied[]> = signal<
    readonly DocxKeywordApplied[]
  >([]);
  /** Whether the placeholders are marked on the pages. On by default. @internal */
  protected readonly highlight: WritableSignal<boolean> = signal(true);
  /** The value draft over the `values` input. @internal */
  protected readonly draft: WritableSignal<ValueDraft> = linkedSignal<
    DocxKeywordValues | undefined,
    ValueDraft
  >({
    source: this.values,
    computation: (values, previous) => {
      const next = valueMap(values);
      // A field that the user changed since the last input keeps the user's text.
      for (const key of previous?.value.edited ?? [])
        next.set(key, previous!.value.values.get(key) ?? '');
      return { values: next, edited: new Set() };
    },
  });

  /** Whether the pane shows: the `open` input when set, else the engine flag. */
  readonly isOpen: Signal<boolean> = computed(() => this.open() ?? this.engineOpen());

  constructor() {
    // Register for as long as the pane exists: the registration enables the control.
    effect((onCleanup) => {
      const editor = this.editor();
      if (!editor) return;
      const off = untracked(() =>
        this.zone.runOutsideAngular(() => editor.setKeywordsPaneChrome())
      );
      this.registered.set(editor);
      onCleanup(() => {
        this.registered.set(null);
        this.zone.runOutsideAngular(off);
      });
    });

    // The pane is sticky in the scroll container, so it reads the container size.
    const layout = injectNavigationLayout();
    effect((onCleanup) => {
      const viewport = layout?.viewport() ?? null;
      if (!viewport) return;
      onCleanup(untracked(() => publishViewportSize(this.element, viewport)));
    });

    // Report each move of the engine flag as a request, and keep a controlled flag on `open`.
    let previous: boolean | null = null;
    let defaulted = false;
    effect(() => {
      const editor = this.registered();
      const flag = this.engineOpen();
      const wanted = this.open();
      const openAtStart = this.defaultOpen();
      // The engine refuses to open the pane before a document loads; try again after a load.
      this.loading();
      untracked(() => {
        if (!editor) {
          previous = null;
          return;
        }
        if (previous === null) previous = flag;
        else if (flag !== previous) {
          previous = flag;
          this.openChange.emit(flag);
        }
        if (wanted !== undefined) {
          if (flag !== wanted && this.toggle(editor)) previous = wanted;
          return;
        }
        // `defaultOpen` opens the pane once, when the engine first lets it.
        if (!defaulted && openAtStart && (flag || this.toggle(editor))) {
          previous = true;
          defaulted = true;
        }
      });
    });
  }

  /** Ask to open or close the pane, as the close button does. @internal */
  protected requestOpen(next: boolean): void {
    if (this.open() !== undefined) {
      this.openChange.emit(next);
      return;
    }
    const editor = this.registered();
    if (editor && untracked(this.engineOpen) !== next) this.toggle(editor);
  }

  /** @internal */
  protected setValue(edit: DocxKeywordValueEdit): void {
    this.draft.update((draft) => ({
      values: new Map(draft.values).set(edit.key, edit.value),
      edited: new Set(draft.edited).add(edit.key),
    }));
    this.valuesChange.emit(this.draft().values);
  }

  private toggle(editor: DocxEditorInstance): boolean {
    return this.zone.runOutsideAngular(() => editor.exec({ type: 'toggleKeywordsPane' }).ok);
  }
}
