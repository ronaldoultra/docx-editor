import {
  Injectable,
  InjectionToken,
  computed,
  inject,
  signal,
  type Provider,
  type Signal,
  type Type,
} from '@angular/core';
import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import type {
  ChromeExportFormat,
  ChromePrintSettings,
  ContentControlWidgetSession,
  InvalidTextFormFieldSession,
  ResolvedChromePrintSettings,
  RevisionMarkupDialogSession,
  CompareDocumentsDialogSession,
  TextFormFieldDialogSession,
} from '@docx-editor.dev/core/editor';

/**
 * A popup component with static inputs. The host renders `component` and sets each entry of
 * `inputs` on it, beside the inputs that the popup gets from the editor, such as `session`.
 * The editor's own inputs win a collision.
 *
 * @public
 */
export interface DocxEditorPopupEntry {
  /** The standalone component to render. */
  readonly component: Type<unknown>;
  /** Static inputs for the component. */
  readonly inputs?: Readonly<Record<string, unknown>>;
}

/**
 * One entry of the popup registry: a standalone component, a component with static inputs, or
 * `false` to turn the popup off.
 *
 * The editor renders the component with `NgComponentOutlet` and sets the inputs in `Inputs`
 * on it. The component reads the editor with `injectDocxEditor()`. A new registry object with the
 * same component keeps the rendered instance and its state. A new session renders a new
 * instance, so no draft of the earlier session stays.
 *
 * @public
 */
// `Inputs` documents the inputs that the editor sets; a component class cannot carry them.
export type DocxEditorPopup<Inputs extends object = Record<string, never>> =
  false | Type<unknown> | DocxEditorPopupEntry;

/**
 * The popups that the editor hosts, by id. An omitted entry keeps the default behavior: the
 * packaged default popup, or the engine's own UI. `false` turns a popup off.
 *
 * @public
 */
export interface DocxEditorPopups {
  /**
   * The value picker of a drop-down list, combo box, date, or building block gallery content
   * control. Inputs: `session`. Omitted, the engine paints its own picker.
   * `DocxEditorContentControlWidgetComponent` renders the packaged picker.
   */
  contentControlWidget?: DocxEditorPopup<{ session: ContentControlWidgetSession }>;
  /**
   * The renderer for checkbox presses. Omitted, the engine toggles the box itself and
   * `contentControlWidget` never sees a checkbox session. Inputs: `session`.
   */
  contentControlCheckbox?: DocxEditorPopup<{ session: ContentControlWidgetSession }>;
  /**
   * The renderer for picture presses. Omitted, the engine opens its own file picker and
   * `contentControlWidget` never sees a picture session. Inputs: `session`.
   */
  contentControlPicture?: DocxEditorPopup<{ session: ContentControlWidgetSession }>;
  /** The message for a value that a protected text form field refuses. Inputs: `session`. */
  invalidTextFormField?: DocxEditorPopup<{ session: InvalidTextFormFieldSession }>;
  /** The hyperlink popup. It registers its own link UI with the engine. */
  hyperlink?: DocxEditorPopup;
  /**
   * The content control inspector, which the `contentControl.inspector` toolbar button opens.
   * `<docx-editor>` renders `<docx-editor-content-control>` when the entry is omitted.
   */
  contentControl?: DocxEditorPopup;
  /** The equation popup. It registers its own equation UI with the engine. */
  equation?: DocxEditorPopup;
  /** A context menu that the editor hosts beside the pages. */
  contextMenu?: DocxEditorPopup;
  /**
   * The page setup dialog that File > Page setup opens. Inputs: `closeHandler`. Omitted, the
   * editor renders `<docx-editor-page-setup-dialog>`. `false` opens nothing.
   */
  pageSetup?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The paragraph dialog that Format > Paragraph and the line spacing menu open. Inputs:
   * `closeHandler`. Omitted, the editor renders `<docx-editor-paragraph-dialog>`. `false` opens
   * nothing.
   */
  paragraph?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The watermark dialog that Insert > Watermark opens. Inputs: `closeHandler`. Omitted, the
   * editor renders `<docx-editor-watermark-dialog>`. `false` opens nothing.
   */
  watermark?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The bookmark dialog that Insert > Bookmark, Ctrl+Shift+F5, and the `openBookmarkDialog`
   * command open. Inputs: `closeHandler`. Omitted, the editor renders
   * `<docx-editor-bookmark-dialog>`. `false` registers no bookmark dialog, so the command and
   * the menu row are disabled.
   */
  bookmark?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The split cells dialog that the table context menu and the toolbar open. Inputs:
   * `closeHandler`. Omitted, the editor renders `<docx-editor-split-cell-dialog>`. `false`
   * opens nothing.
   */
  splitCell?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The field options dialog of a legacy text form field. Inputs: `session`. Omitted, the
   * editor renders `<docx-editor-text-form-field-dialog>`. `false` cancels each session.
   */
  textFormField?: DocxEditorPopup<{ session: TextFormFieldDialogSession }>;
  /**
   * The Track changes options dialog that the `review.revisionMarkup` toolbar control and the
   * `openRevisionMarkupDialog` command open. Inputs: `session`. Omitted, the editor renders
   * `<docx-editor-revision-markup-dialog>`. `false` cancels each session.
   */
  revisionMarkup?: DocxEditorPopup<{ session: RevisionMarkupDialogSession }>;
  /**
   * The Compare documents dialog that the Review menu and the `openCompareDocumentsDialog`
   * command open. Requires the review module. Inputs: `session`. Omitted, the editor renders
   * `<docx-editor-compare-documents-dialog>`. `false` cancels each session.
   */
  compareDocuments?: DocxEditorPopup<{ session: CompareDocumentsDialogSession }>;
  /**
   * The progress and error popup of File > Export. Inputs: `open`, `format`, `pending`,
   * `error`, and `closeHandler`. Omitted, the menu bar renders
   * `<docx-editor-export-dialog>`. `false` shows nothing, and the export still runs.
   */
  export?: DocxEditorPopup<{
    open: boolean;
    format: ChromeExportFormat;
    pending: boolean;
    error: string;
    closeHandler: () => void;
  }>;
  /**
   * The popup of File > Print: the print settings, the progress, and the failure. Inputs:
   * `open`, `pending`, `error`, `url`, `closeHandler`, `choosing`, `settings`,
   * `settingsChangeHandler`, and `printHandler`. Omitted, the menu bar renders
   * `<docx-editor-print-dialog>` with the settings step. A component asks for the settings
   * step with the menu bar's `printSettings` input. `false` shows nothing and prints the
   * current view.
   */
  print?: DocxEditorPopup<{
    open: boolean;
    pending: boolean;
    error: string;
    url: string;
    closeHandler: () => void;
    choosing: boolean;
    settings: ResolvedChromePrintSettings;
    settingsChangeHandler: (change: ChromePrintSettings) => void;
    printHandler: () => void;
  }>;
  /**
   * The message for a picture that the insert refuses. Inputs: `message` and `closeHandler`.
   * Omitted, the editor renders `<docx-editor-image-insert-error-dialog>`. `false` shows
   * nothing.
   */
  imageInsertError?: DocxEditorPopup<{ message: string; closeHandler: () => void }>;
  /**
   * The properties dialog of the selected picture, which the `image.properties` toolbar button
   * opens. Inputs: `closeHandler`. Omitted, the editor renders
   * `<docx-editor-image-properties-dialog>`. `false` opens nothing.
   */
  imageProperties?: DocxEditorPopup<{ closeHandler: () => void }>;
  /**
   * The description popup of the selected picture, which the `image.altText` toolbar button
   * opens. Inputs: `panelId`, `value`, `valueChangeHandler`, `applyHandler`, `closeHandler`,
   * and `enabled`. Omitted, the button renders `<docx-editor-image-alt-text-popup>`. `false`
   * opens nothing.
   */
  imageAltText?: DocxEditorPopup<{
    panelId: string;
    value: string;
    valueChangeHandler: (value: string) => void;
    applyHandler: () => void;
    closeHandler: () => void;
    enabled: boolean;
  }>;
  /**
   * The note properties dialog that the note menu and the note bar open. Inputs:
   * `closeHandler` and `applyHandler`. Omitted, `<docx-editor-notes-chrome>` renders
   * `<docx-editor-note-properties-dialog>`. `false` opens nothing.
   */
  noteProperties?: DocxEditorPopup<{
    closeHandler: () => void;
    applyHandler: (command: EditorCommand) => void;
  }>;
  /**
   * The menu that a right-click on a note shows. Inputs: the inputs of
   * `<docx-editor-notes-context-menu>`, which renders when the entry is omitted. `false` leaves
   * the press to the document menu.
   */
  notesContextMenu?: DocxEditorPopup<{
    scopeId: string;
    noteKind: 'footnote' | 'endnote';
    noteId: number;
    x: number;
    y: number;
    deleteHandler: () => void;
    convertHandler: () => void;
    convertAllHandler: () => void;
    openPropertiesHandler: () => void;
    closeHandler: () => void;
    deleteEnabled: boolean;
    convertEnabled: boolean;
    convertAllEnabled: boolean;
    deleteDisabledReason: string | undefined;
    convertDisabledReason: string | undefined;
    convertAllDisabledReason: string | undefined;
  }>;
  /**
   * The hover preview of a note reference mark. Inputs: `scopeId`, `text`, `x`, and `y`.
   * Omitted, `<docx-editor-notes-chrome>` renders `<docx-editor-note-preview>`. `false` shows
   * nothing.
   */
  notePreview?: DocxEditorPopup<{ scopeId: string; text: string; x: number; y: number }>;
}

/**
 * The popup registry for every editor root below the provider. A root's `popups` input replaces
 * single entries of it.
 *
 * @example
 * ```ts
 * providers: [provideDocxEditorPopups({ hyperlink: MyLinkPopupComponent })]
 * ```
 *
 * @public
 */
export const DOCX_EDITOR_POPUPS = new InjectionToken<DocxEditorPopups>('DOCX_EDITOR_POPUPS');

/** Provide the popup registry for the editor roots below. @public */
export function provideDocxEditorPopups(popups: DocxEditorPopups): Provider {
  return { provide: DOCX_EDITOR_POPUPS, useValue: popups };
}

/**
 * The registry of one editor root: the provided `DOCX_EDITOR_POPUPS`, with the root's `popups`
 * input over it.
 *
 * @internal
 */
@Injectable()
export class DocxEditorPopupRegistry {
  private readonly provided = inject(DOCX_EDITOR_POPUPS, { optional: true });
  private readonly source = signal<() => DocxEditorPopups | undefined>(() => undefined);

  /** The resolved registry. */
  readonly popups: Signal<DocxEditorPopups> = computed(() => {
    const own = this.source()();
    if (!own) return this.provided ?? {};
    return this.provided ? { ...this.provided, ...own } : own;
  });

  /** Read the root's own entries from `source`, which can read signals. */
  use(source: () => DocxEditorPopups | undefined): void {
    this.source.set(source);
  }
}

const NO_POPUPS: Signal<DocxEditorPopups> = signal<DocxEditorPopups>({}).asReadonly();

/**
 * The popup registry of the enclosing editor root, as a signal. Outside a root, it holds the
 * provided `DOCX_EDITOR_POPUPS`, or an empty registry. Call it in an injection context.
 *
 * @public
 */
export function injectDocxEditorPopups(): Signal<DocxEditorPopups> {
  const registry = inject(DocxEditorPopupRegistry, { optional: true });
  if (registry) return registry.popups;
  const provided = inject(DOCX_EDITOR_POPUPS, { optional: true });
  return provided ? signal(provided).asReadonly() : NO_POPUPS;
}

/** The component of an entry, or `null` for an omitted or turned-off entry. @internal */
export function popupComponent(entry: DocxEditorPopup<object> | undefined): Type<unknown> | null {
  if (!entry) return null;
  return typeof entry === 'function' ? entry : entry.component;
}

/** The static inputs of an entry with the editor's inputs over them. @internal */
export function popupInputs(
  entry: DocxEditorPopup<object> | undefined,
  inputs: Readonly<Record<string, unknown>>
): Record<string, unknown> {
  const own = entry && typeof entry !== 'function' ? entry.inputs : undefined;
  return own ? { ...own, ...inputs } : { ...inputs };
}
