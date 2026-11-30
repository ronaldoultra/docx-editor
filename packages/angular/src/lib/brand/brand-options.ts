// The `brand` input of `<docx-editor>` and of `docxEditorRoot`: the client brand standards.

import type { DocxBrand, DocxBrandApplyPolicy } from '@docx-editor.dev/core/contracts/editor';

/**
 * The options of the client brand. The `brand` input of `<docx-editor>` takes them.
 *
 * @example
 * ```ts
 * readonly brand = computed<DocxEditorBrandOptions>(() => ({
 *   brands: [aurora, horizonte],
 *   active: this.client(),
 *   picker: true,
 *   onActiveChange: (id) => this.client.set(id),
 * }));
 * ```
 *
 * @public
 */
export interface DocxEditorBrandOptions {
  /** The brands that the host knows, in the order that the brand control lists them. */
  readonly brands: readonly DocxBrand[];
  /**
   * The id of the active brand, or `null` for no brand. Set it to control the active brand: a
   * choice in the brand control then only emits `brandActiveChange`, and a change of this value
   * applies the new brand. Omit it to let the editor keep the choice. An omitted value starts
   * with the only brand of a one-item list, and with no brand for a longer list.
   */
  readonly active?: string | null;
  /**
   * When the active brand applies automatically. `'blank'` (the default) applies it to a
   * document that has no brand. `'open'` applies it to each document that opens. `'manual'`
   * applies it only on a choice in the brand control or an `applyBrand` call.
   */
  readonly apply?: DocxBrandApplyPolicy;
  /** Show the brand control in the toolbar. It shows only with two or more brands. Defaults to `false`. */
  readonly picker?: boolean;
  /** Receives the id of the brand that the user picks in the brand control, or `null` for **None**. */
  readonly onActiveChange?: (id: string | null) => void;
}

/**
 * The values that the `brand` input accepts: one brand, a list of brands, the options, or
 * `false` (or `null`) for no brand.
 *
 * @public
 */
export type DocxEditorBrandInput =
  DocxBrand | readonly DocxBrand[] | DocxEditorBrandOptions | false | null | undefined;

/**
 * The `brand` input: a single brand or a list becomes the options, and `false`, `null`, or
 * `undefined` gives `null`, which turns the brand off.
 *
 * @internal
 */
export function brandOption(value: DocxEditorBrandInput): DocxEditorBrandOptions | null {
  if (value === false || value === null || value === undefined) return null;
  if (Array.isArray(value)) return { brands: value as readonly DocxBrand[] };
  if (typeof value !== 'object') return null;
  if ('brands' in value && Array.isArray(value.brands)) return value as DocxEditorBrandOptions;
  return { brands: [value as DocxBrand] };
}

/** The active brand id that an uncontrolled brand starts with. @internal */
export function initialBrandId(options: DocxEditorBrandOptions | null): string | null {
  if (!options) return null;
  if (options.active !== undefined) return options.active;
  return options.brands.length === 1 ? (options.brands[0]?.id ?? null) : null;
}
