import { isPlatformBrowser } from '@angular/common';
import {
  DestroyRef,
  Directive,
  ElementRef,
  NgZone,
  PLATFORM_ID,
  computed,
  effect,
  inject,
  input,
  output,
  signal,
  untracked,
  type OnInit,
} from '@angular/core';
import type {
  DocumentChange,
  DocumentSource,
  DocumentOpenFailure,
  Editor,
  EditorError,
  EditorFontError,
  EditorSnapshot,
  ExecResult,
  TableInteractionLabelKey,
  ZoomMode,
} from '@docx-editor.dev/core/contracts/editor';
import {
  createDocxEditor,
  hostWindowOf,
  resolveRevisionMarkup,
  type ContentLockPolicy,
  type DocxEditorConfig,
  type DocxEditorInstance,
  type EditorModule,
  type FieldResultsMode,
  type FontShapingOptions,
  type ImageDecodePort,
  type LockedControlNavigation,
  type ResolvedRevisionMarkup,
  type ReviewDisplayMode,
  type RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import {
  brandOption,
  type DocxEditorBrandInput,
  type DocxEditorBrandOptions,
} from './brand/brand-options';
import { DocxBrandState, mergeBrandFonts, type DocxBrandApplyEvent } from './brand/brand-state';
import { resolveIsDark, subscribeSystemDark, type DocxEditorColorMode } from './color-mode';
import { DocxContentControlChrome } from './content-control/content-control-state';
import { DocxEditorContext } from './context';
import { DocxDialogHost } from './dialog/dialog-host';
import { DocxHyperlinkPopupRegistry } from './hyperlink/hyperlink-state';
import { DocxImageInsert } from './images/image-insert';
import { injectTranslation } from './i18n';
import { DocxNavigationLayout } from './navigation/navigation-layout';
import { DocxReviewRail, ReviewRailContext } from './review/review-rail';
import { DocxEditorPopupRegistry, type DocxEditorPopups } from './popups/popup-config';
import {
  snapOption,
  type DocxEditorResolvedSnapOptions,
  type DocxEditorSnapInput,
} from './snap/snap-options';
import { DocxSnapState } from './snap/snap-state';
import {
  applyZoomInputs,
  warnCreationOptionChanged,
  type AppliedZoom,
  type CreationOption,
} from './root-options';
import {
  PACKAGED_REVISION_STYLE_REGISTRY,
  RevisionStyleRegistry,
} from './review/revision-style-registry';
import {
  PACKAGED_UNSUPPORTED_REGISTRY,
  UnsupportedElementRegistry,
} from './unsupported/unsupported-element-registry';

/**
 * The host editing mode. `'edit'` allows edits. `'view'` shows the pages read-only.
 * `'suggesting'` records edits as tracked changes.
 *
 * @public
 */
export type DocxEditorRootMode = 'edit' | 'view' | 'suggesting';

/** The font sources that the `fonts` input accepts. @public */
export type DocxEditorFonts = NonNullable<DocxEditorConfig['fonts']>;

/** A translation function for labels that the engine paints, such as form controls. @public */
export type DocxEditorTranslate = (key: string, params?: Record<string, string | number>) => string;

/**
 * Create one editor engine for the content of this element, and provide it to every part
 * inside: the viewport, the content, and the chrome. Two roots on one page have two independent
 * engines. The root destroys its engine when Angular destroys the root.
 *
 * The root renders no element of its own, so put it on an element or on an `ng-container`.
 * Engine work runs outside the Angular zone. Only the outputs and the state that templates read
 * enter the zone again. On the server, the root creates no engine.
 *
 * @example
 * ```html
 * <ng-container docxEditorRoot [document]="bytes()" (change)="dirty.set(true)">
 *   <docx-editor-viewport>
 *     <docx-editor-content />
 *   </docx-editor-viewport>
 * </ng-container>
 * ```
 *
 * @public
 */
@Directive({
  selector: '[docxEditorRoot]',
  exportAs: 'docxEditorRoot',
  providers: [
    DocxEditorContext,
    DocxEditorPopupRegistry,
    DocxHyperlinkPopupRegistry,
    DocxDialogHost,
    DocxNavigationLayout,
    DocxReviewRail,
    {
      provide: ReviewRailContext,
      useFactory: () => inject(DocxReviewRail).registry,
    },
    DocxImageInsert,
    DocxContentControlChrome,
    DocxSnapState,
    DocxBrandState,
    {
      // Inside `<docx-editor>`, the declarations in its content register with its registry.
      provide: UnsupportedElementRegistry,
      useFactory: (): UnsupportedElementRegistry =>
        inject(PACKAGED_UNSUPPORTED_REGISTRY, { optional: true, skipSelf: true }) ??
        new UnsupportedElementRegistry(),
    },
    {
      // Inside `<docx-editor>`, the style declarations in its content register here too.
      provide: RevisionStyleRegistry,
      useFactory: (): RevisionStyleRegistry =>
        inject(PACKAGED_REVISION_STYLE_REGISTRY, { optional: true, skipSelf: true }) ??
        new RevisionStyleRegistry(),
    },
  ],
})
export class DocxEditorRootDirective implements OnInit {
  /**
   * The document to open. A new value opens the new document in the same engine with
   * `load()`. The engine does not copy bytes, so do not change them after you pass them.
   */
  readonly document = input<DocumentSource | null | undefined>(undefined);

  /** The host editing mode. Omit it to let the document's tracking setting select the mode. */
  readonly mode = input<DocxEditorRootMode | undefined>(undefined);

  /** The color theme of the chrome. A change applies without a new engine. */
  readonly colorMode = input<DocxEditorColorMode | undefined>(undefined);

  /**
   * The BCP-47 locale for date input and labels that the engine makes. Defaults to the language
   * of the active catalog, which is `pt-BR` without a catalog.
   * For chrome translations, use `docxEditorI18n` or `provideDocxEditorI18n()`.
   */
  readonly locale = input<string | undefined>(undefined);

  /** Labels that the engine paints. Defaults to the active translations. */
  readonly translate = input<DocxEditorTranslate | undefined>(undefined);

  /** The author of later comments, replies, and tracked changes. */
  readonly author = input<string | undefined>(undefined);

  /** The zoom factor, where `1` is 100 percent. A change applies without a new engine. */
  readonly zoom = input<number | undefined>(undefined);

  /** A fixed zoom, or a zoom that fits the page or its width to the viewport. */
  readonly zoomMode = input<ZoomMode | 'auto' | undefined>(undefined);

  /**
   * How the reader edits saved field results. `'atomic'` (the default) keeps each field one unit.
   * `'editable'` allows edits inside the saved result. The engine reads it once, when the root
   * creates it. A later change has no effect, and a development build warns once.
   */
  readonly fieldResults = input<FieldResultsMode | undefined>(undefined);

  /**
   * Relaxes content-control locks. With `allowFormattingInLockedContent: true`, readers can
   * format locked controls while their text stays protected. Read once, as `fieldResults` is.
   */
  readonly contentLockPolicy = input<ContentLockPolicy | undefined>(undefined);

  /**
   * How the caret moves through an inline content control whose content is locked.
   * `'characters'` (the default) steps through its characters, as Word does. `'atomic'` makes
   * the control one caret unit. Read once, as `fieldResults` is.
   */
  readonly lockedControlNavigation = input<LockedControlNavigation | undefined>(undefined);

  /**
   * Font sources: a configuration, fragments, or a resolver. A new value replaces the fonts of
   * the same engine with `setFonts`, so edits and undo history stay.
   */
  readonly fonts = input<DocxEditorFonts | undefined>(undefined);

  /**
   * Font shaping limits. A changed `maxFontBytes` creates a new engine, which opens the
   * `document` input again. An equal new object changes nothing.
   */
  readonly fontShaping = input<FontShapingOptions | undefined>(undefined);

  /**
   * Engine modules, such as the review module that `'suggesting'` needs. A new array creates a
   * new engine, which opens the `document` input again.
   */
  readonly modules = input<readonly EditorModule[] | undefined>(undefined);

  /**
   * The decoder for raster images. A new port creates a new engine, which opens the
   * `document` input again. Destroying the engine aborts the decodes that are still running.
   */
  readonly imageDecodePort = input<ImageDecodePort | undefined>(undefined);

  /**
   * The popups that the root hosts, by id. Each entry replaces the same entry of a provided
   * `DOCX_EDITOR_POPUPS`. A change applies at once: a new component renders, and `false` removes
   * the popup.
   */
  readonly popups = input<DocxEditorPopups | undefined>(undefined);

  /**
   * Snapping and alignment guides while you move a floating box or drop a text block. `false`
   * turns them off. `true` or no value uses the defaults: lines, objects, page, and the drawing
   * grid on, the column grid off, and a 6 px distance. An object sets the fields that it has.
   */
  readonly snap = input<DocxEditorResolvedSnapOptions | null, DocxEditorSnapInput>(
    snapOption(undefined),
    { transform: snapOption }
  );

  /**
   * The viewer's revision markup: how insertions, deletions, moves, and format changes look.
   * These settings are local to the viewer and do not go into the file. With a value, the root
   * controls the settings: a change from the Track changes options dialog emits
   * `revisionMarkupChange`, and the root then applies this input again. Set the input from the
   * output to keep the change. Omitted, the engine keeps the settings itself.
   */
  readonly revisionMarkup = input<RevisionMarkupOptions | undefined>(undefined);

  /**
   * The first review display: `'all-markup'`, `'simple-markup'`, `'proposed'`, or `'original'`.
   * A markup display needs a review module in `modules`. Without a value, the engine shows all
   * markup when it has a review module, and the proposed text when it has none. The engine reads
   * it once, as `fieldResults` is. The viewer then changes the display from the Review menu.
   */
  readonly reviewDisplayMode = input<ReviewDisplayMode | undefined>(undefined);

  /**
   * The accessible names of the table furniture on the pages, such as the insert-row button.
   * Without a value, the root's translation gives them, so they follow `locale` and `translate`.
   * A change applies at once.
   */
  readonly tableInteractionLabel = input<((key: TableInteractionLabelKey) => string) | undefined>(
    undefined
  );

  /**
   * The client brand standards: one brand, a list, the options, or `false`. The active brand
   * applies to an opened document by the `apply` policy, before the engine opens it, so that
   * apply is not an undo step. A later change of the active brand applies it as one undo step.
   * A change of the input does not create a new engine.
   */
  readonly brand = input<DocxEditorBrandOptions | null, DocxEditorBrandInput>(null, {
    transform: brandOption,
  });

  /** Emits after each brand apply by a command, and after a refused open-time apply. */
  readonly brandApply = output<DocxBrandApplyEvent>();

  /** Emits the brand id that the user picks in the brand control, or `null` for **None**. */
  readonly brandActiveChange = output<string | null>();

  /** Emits once for each engine, when it finished opening its first document. */
  readonly ready = output<Editor>();

  /** Emits when a font fails to load. The engine keeps measuring with its fallback. */
  readonly fontError = output<EditorFontError>();

  /** Emits for each change that the engine commits: an edit, undo, redo, or a load. */
  readonly change = output<DocumentChange>();

  /** Emits the snapshot after each selection change that the engine publishes. */
  readonly selectionChange = output<EditorSnapshot>();

  /** Emits the errors that the engine publishes, such as a refused command or document. */
  readonly error = output<EditorError>();

  /**
   * Emits when the engine refuses to open a document: a damaged file, a file that is not DOCX,
   * or a file over the size limits. The snapshot's `openFailure` holds the same value.
   */
  readonly openFailure = output<DocumentOpenFailure>();

  /**
   * Emits the resolved revision markup when the engine's settings change, for example from the
   * Track changes options dialog. The root's own `revisionMarkup` input does not emit it.
   */
  readonly revisionMarkupChange = output<ResolvedRevisionMarkup>();

  /** The context that this root provides. */
  readonly context = inject(DocxEditorContext, { self: true });

  private readonly zone = inject(NgZone);
  private readonly host = inject(ElementRef<Node>);
  private readonly isBrowser = isPlatformBrowser(inject(PLATFORM_ID));
  private readonly translation = injectTranslation();

  /** The `locale` input, or the language of the active catalog. */
  private readonly resolvedLocale = computed(() => this.locale() ?? this.translation.lang());
  private readonly systemDark = signal(false);
  private readonly releases: Array<() => void> = [];
  private readonly unsupported = inject(UnsupportedElementRegistry, { self: true });
  private readonly revisionStyles = inject(RevisionStyleRegistry, { self: true });
  private readonly brandState = inject(DocxBrandState, { self: true });
  /** The `document` input with the active brand applied by the policy. */
  private readonly openSource = computed(() => {
    const source = this.document();
    return untracked(() => this.brandState.prepare(source));
  });
  /** The `fonts` input with the font sources of the active brand. */
  private readonly brandFonts = computed(() =>
    mergeBrandFonts(this.fonts(), this.brandState.activeBrand())
  );
  private loaded: DocumentSource | null | undefined;
  private appliedMode: DocxEditorRootMode | undefined;
  private readonly appliedZoom: AppliedZoom = { zoom: undefined, mode: undefined };
  private readonly created: Partial<Record<CreationOption, unknown>> = {};
  /** The inputs that the current engine was created with; a change creates a new engine. */
  private createdWith: readonly unknown[] = [];
  /** The fonts that the current engine holds: created with, or last given to `setFonts`. */
  private appliedFonts: DocxEditorFonts | undefined;
  /** Counts the engine's markup changes, so the `revisionMarkup` input applies again after one. */
  private readonly markupRevision = signal(0);
  /** True while the root gives the engine its `revisionMarkup` input. */
  private applyingMarkup = false;

  /** The function that the engine uses for its labels. */
  private readonly translateResolver = computed<DocxEditorTranslate>(() => {
    const custom = this.translate();
    if (custom) return custom;
    const t = this.translation.t();
    return (key, params) => t(key as Parameters<typeof t>[0], params);
  });

  /** The table furniture labels: the input, or the root's translation. */
  private readonly tableLabel = computed<(key: TableInteractionLabelKey) => string>(() => {
    const custom = this.tableInteractionLabel();
    if (custom) return custom;
    const translate = this.translateResolver();
    return (key) => translate(key);
  });

  /** One resolver for the engine's life. It reads the current labels at each call. */
  private readonly liveTableLabel = (key: TableInteractionLabelKey): string =>
    untracked(this.tableLabel)(key);

  constructor() {
    inject(DocxEditorPopupRegistry, { self: true }).use(() => this.popups());
    inject(DocxSnapState, { self: true }).use(() => this.snap());
    this.brandState.use(() => this.brand());
    this.brandState.connect({
      apply: (event) => this.brandApply.emit(event),
      activeChange: (id) => this.brandActiveChange.emit(id),
    });
    this.context.useTranslate(() => this.translateResolver());
    this.context.useDark(() => resolveIsDark(this.colorMode() ?? 'light', this.systemDark()));
    effect((onCleanup) => {
      if (this.colorMode() !== 'system' || !this.isBrowser) return;
      const view = hostWindowOf(this.host.nativeElement);
      onCleanup(subscribeSystemDark(view, (dark) => this.systemDark.set(dark)));
    });
    this.whenEditor((editor) => {
      const source = this.openSource();
      if (source === undefined || source === null || source === this.loaded) return;
      this.loaded = source;
      editor.load(source);
      // A load into an engine without an attached surface publishes no event.
      untracked(() => this.context.refresh());
    });
    this.whenEditor((editor) => {
      const mode = this.mode();
      if (mode === this.appliedMode) return;
      this.appliedMode = mode;
      editor.setMode(mode);
    });
    this.whenEditor((editor) => editor.setLocale(this.resolvedLocale()));
    this.whenEditor((editor) => editor.setAuthor(this.author()));
    this.whenEditor((editor) => editor.setTranslate(this.translateResolver()));
    // The resolver stays the same. The call makes the pages paint the new labels.
    this.whenEditor((editor) => {
      this.tableLabel();
      editor.setTableInteractionLabel(this.liveTableLabel);
    });
    this.whenEditor((editor) =>
      applyZoomInputs(editor, this.appliedZoom, this.zoom(), this.zoomMode())
    );
    for (const option of [
      'fieldResults',
      'contentLockPolicy',
      'lockedControlNavigation',
      'reviewDisplayMode',
    ] as const) {
      this.whenEditor(() =>
        warnCreationOptionChanged(option, this.created[option], this[option]())
      );
    }
    this.whenEditor((editor) => {
      this.markupRevision();
      const settings = this.revisionMarkup();
      if (settings === undefined) return;
      const resolved = resolveRevisionMarkup(settings);
      if (JSON.stringify(resolved) === JSON.stringify(editor.snapshot().revisionMarkup)) return;
      this.applyingMarkup = true;
      try {
        editor.setRevisionMarkup(resolved);
      } finally {
        this.applyingMarkup = false;
      }
    });
    this.whenEditor((editor) => {
      const fonts = this.brandFonts();
      if (fonts === this.appliedFonts) return;
      this.appliedFonts = fonts;
      // Rejects only after destroy. Font failures report through `fontError`.
      editor.setFonts(fonts).catch(() => {});
    });
    effect(() => {
      const next = this.constructionInputs();
      untracked(() => {
        const editor = this.context.editor();
        if (!editor || next.every((value, index) => value === this.createdWith[index])) return;
        this.zone.runOutsideAngular(() => {
          this.release();
          this.create();
        });
      });
    });
    let reportedFailure: DocumentOpenFailure | null = null;
    effect(() => {
      // The engine publishes a refused open as a state change, so read it after each tick.
      this.context.revision();
      const editor = this.context.editor();
      const failure = editor ? (untracked(() => editor.snapshot()).openFailure ?? null) : null;
      if (failure === reportedFailure) return;
      reportedFailure = failure;
      if (failure) untracked(() => this.openFailure.emit(failure));
    });
    inject(DestroyRef).onDestroy(() => this.release());
  }

  /**
   * Apply the brand with `id` from the `brand` input, or remove the brand content with `null`,
   * as one undo step. Emits `brandApply`. An unknown id returns a `notFound` refusal and
   * changes nothing.
   */
  applyBrand(id: string | null): ExecResult {
    return this.brandState.apply(id);
  }

  ngOnInit(): void {
    if (!this.isBrowser) return;
    this.zone.runOutsideAngular(() => this.create());
  }

  /** Run `apply` outside the zone with the engine, each time it or a signal it reads changes. */
  private whenEditor(apply: (editor: DocxEditorInstance) => void): void {
    effect(() => {
      const editor = this.context.editor();
      if (!editor) return;
      // Read the inputs here, so the effect runs again when they change.
      this.zone.runOutsideAngular(() => apply(editor));
    });
  }

  /** The inputs that the engine reads only when it is created. */
  private constructionInputs(): readonly unknown[] {
    return [this.modules(), this.fontShaping()?.maxFontBytes, this.imageDecodePort()];
  }

  private create(): void {
    const source = untracked(this.openSource);
    const fonts = untracked(this.brandFonts);
    const fontShaping = untracked(this.fontShaping);
    const modules = untracked(this.modules);
    const imageDecodePort = untracked(this.imageDecodePort);
    const mode = untracked(this.mode);
    const locale = untracked(this.resolvedLocale);
    const author = untracked(this.author);
    const zoom = untracked(this.zoom);
    const zoomMode = untracked(this.zoomMode);
    const fieldResults = untracked(this.fieldResults);
    const contentLockPolicy = untracked(this.contentLockPolicy);
    const lockedControlNavigation = untracked(this.lockedControlNavigation);
    const revisionStyles = this.revisionStyles.current();
    const revisionMarkup = untracked(this.revisionMarkup);
    const reviewDisplayMode = untracked(this.reviewDisplayMode);
    const editor = createDocxEditor({
      unsupportedElementRules: this.unsupported.current(),
      ...(revisionStyles !== undefined ? { revisionStyles } : {}),
      ...(revisionMarkup !== undefined ? { revisionMarkup } : {}),
      ...(reviewDisplayMode !== undefined ? { reviewDisplayMode } : {}),
      ...(source !== undefined && source !== null ? { document: source } : {}),
      ...(mode !== undefined ? { mode } : {}),
      ...(locale !== undefined ? { locale } : {}),
      ...(author !== undefined ? { author } : {}),
      ...(zoom !== undefined ? { zoom } : {}),
      ...(zoomMode !== undefined ? { zoomMode } : {}),
      ...(fieldResults !== undefined ? { fieldResults } : {}),
      ...(contentLockPolicy !== undefined ? { contentLockPolicy } : {}),
      ...(lockedControlNavigation !== undefined ? { lockedControlNavigation } : {}),
      ...(fonts !== undefined ? { fonts } : {}),
      ...(fontShaping !== undefined ? { fontShaping } : {}),
      ...(modules !== undefined ? { modules } : {}),
      ...(imageDecodePort !== undefined ? { imageDecodePort } : {}),
      translate: untracked(this.translateResolver),
      tableInteractionLabel: this.liveTableLabel,
      onFontError: (error) => this.zone.run(() => this.fontError.emit(error)),
    });
    this.createdWith = untracked(() => this.constructionInputs());
    this.appliedFonts = fonts;
    this.loaded = source;
    this.appliedMode = mode;
    this.appliedZoom.zoom = zoom;
    this.appliedZoom.mode = zoomMode;
    Object.assign(this.created, {
      fieldResults,
      contentLockPolicy,
      lockedControlNavigation,
      reviewDisplayMode,
    });
    this.releases.push(
      editor.on('change', (change) => this.zone.run(() => this.change.emit(change))),
      editor.on('selectionChange', (snapshot) =>
        this.zone.run(() => this.selectionChange.emit(snapshot))
      ),
      editor.on('error', (error) => this.zone.run(() => this.error.emit(error))),
      editor.on('revisionMarkupChange', (settings) => {
        if (this.applyingMarkup) return;
        this.zone.run(() => this.revisionMarkupChange.emit(settings));
        this.markupRevision.update((count) => count + 1);
      })
    );
    this.releases.push(this.context.connect(editor));
    this.revisionStyles.connect(editor);
    this.unsupported.connect(editor);
    this.emitReadyWhenOpen(editor);
  }

  private emitReadyWhenOpen(editor: DocxEditorInstance): void {
    const fire = () => this.zone.run(() => this.ready.emit(editor));
    if (!editor.snapshot().isOpening) {
      // After the constructor and the first effects, as for a document that opens later.
      queueMicrotask(() => {
        if (this.context.editor() === editor) fire();
      });
      return;
    }
    const off = editor.on('change', () => {
      off();
      fire();
    });
    this.releases.push(off);
  }

  private release(): void {
    for (const off of this.releases.splice(0)) off();
    const editor = untracked(this.context.editor);
    this.context.connect(null);
    this.revisionStyles.connect(null);
    this.unsupported.connect(null);
    if (editor) this.zone.runOutsideAngular(() => editor.destroy());
  }
}
