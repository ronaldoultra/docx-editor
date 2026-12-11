// The options of the keywords pane in `<docx-editor>` and of `<docx-editor-keywords>`.

import type { DocxEditorTranslate } from '../root.directive';
import type {
  DocxKeywordOptions,
  DocxKeywordReplaceOutcome,
  DocxKeywordValues,
} from './keyword-replace';
import type { DocxKeywordRestoreOutcome } from './keyword-restore';

/**
 * A key that the host knows, such as `person` for `{{ person }}`. The pane shows the key even
 * when the document does not contain it.
 *
 * @public
 */
export interface DocxKeywordKey {
  /** The key inside the placeholder, such as `person`. */
  readonly key: string;
  /** The text that the pane shows in place of the key, such as `Customer`. Shown as text. */
  readonly label?: string;
  /** A short help text under the label. Shown as text. */
  readonly description?: string;
}

/**
 * The options of the keywords pane. The `keywords` input of `<docx-editor>` takes them, and each
 * field sets the input or output of `<docx-editor-keywords>` with the same name.
 *
 * @example
 * ```ts
 * readonly keywords: DocxEditorKeywordsOptions = {
 *   keys: [{ key: 'person', label: 'Customer' }],
 *   values: { person: 'João' },
 * };
 * ```
 *
 * @public
 */
export interface DocxEditorKeywordsOptions {
  /**
   * The keys that the host knows, in the order the pane lists them. The pane also lists each
   * other key that it finds in the document, after these.
   */
  readonly keys?: readonly DocxKeywordKey[];
  /**
   * The values that fill the value fields, for example from a service record. A new object
   * replaces the fields that the user did not change since the last one.
   */
  readonly values?: DocxKeywordValues;
  /** Receives the full value map after each edit of a value field. */
  readonly onValuesChange?: (values: ReadonlyMap<string, string>) => void;
  /** The keys of the insert buttons. Defaults to every key that the pane lists. */
  readonly insertKeys?: readonly string[];
  /**
   * The open state. Set it to control the pane: a request then only calls `onOpenChange`, and
   * the pane keeps this state until the host changes it.
   */
  readonly open?: boolean;
  /** Open an uncontrolled pane once, after the editor starts. Defaults to `false`. */
  readonly defaultOpen?: boolean;
  /** Receives `true` when the user asks to open the pane, and `false` to close it. */
  readonly onOpenChange?: (open: boolean) => void;
  /** Which inline edge of the viewport the pane docks to. Defaults to `'end'`. */
  readonly side?: 'start' | 'end';
  /** The width of the pane, in px. Defaults to `300`. */
  readonly paneWidth?: number;
  /** The pane title. Defaults to the translated `keywords.title`. */
  readonly title?: string;
  /** A label translator. Falls back to the root translator and the active catalog. */
  readonly t?: DocxEditorTranslate;
  /** Receives the outcome of each replace action of the pane. */
  readonly onReplace?: (outcome: DocxKeywordReplaceOutcome) => void;
  /**
   * Receives the outcome of each restore action of the pane. After a replacement, the replace
   * button becomes **Restore keywords**, which puts the placeholders back over their values.
   */
  readonly onRestore?: (outcome: DocxKeywordRestoreOutcome) => void;
  /** The delimiters and key matching of the placeholders. */
  readonly options?: DocxKeywordOptions;
}

/**
 * The `keywords` input of `<docx-editor>`: `true`, an attribute, or `undefined` shows the pane
 * with its defaults, an object sets its options, and `false`, `'false'` or `null` removes it.
 *
 * @internal
 */
export function keywordsOption(
  value: boolean | string | DocxEditorKeywordsOptions | null | undefined
): DocxEditorKeywordsOptions | null {
  if (value === false || value === null || value === 'false') return null;
  return typeof value === 'object' ? value : {};
}
