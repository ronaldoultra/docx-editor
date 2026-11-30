// Host chrome for client brands: the brand list behind the `design.brand` control.
//
// The host owns the brands; the engine holds only the list that the last registration gave,
// so the control can resolve a picked id to a brand and run `applyBrand`. While no list is
// registered, or the list is empty, the control is disabled with a translated reason, the
// same way `insert.keywords` is while no keywords pane is registered.
//
// The registration lives on the editor, not on a surface: chrome mounts after the editor
// exists, and a document that reloads must keep it.

import type {
  CanResult,
  DocxBrand,
  Editor,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import type { ChromeSlotId } from './chrome-controls.ts';
import type { EditorTranslate } from './docx-editor-host-config.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { readPackageBrandId } from '../store/package/brand-package.ts';

/** The English refusal while no brand list is registered; `brand.disabled.noBrands` translates it. */
export const NO_BRANDS = 'no brand list is registered';

/**
 * The brand list a host registers for the `design.brand` control.
 *
 * @public
 */
export interface BrandChromeOptions {
  /** The brands the control lists after **None**, in this order. Ids must be unique. */
  readonly brands: readonly DocxBrand[];
}

/** What the `design.brand` control asks of the registered brand list. */
export interface BrandRequests {
  /** The registered brands, or an empty list. */
  readonly list: () => readonly DocxBrand[];
  /** The refusal while no brand is registered, with the translated reason; else null. */
  readonly refusal: () => CanResult | null;
}

// Keyed by facade, so the toolbar can reach the list without a member on the public instance.
const requestsByEditor = new WeakMap<object, BrandRequests>();

/** The brand list registry of one editor. The last live registration wins. */
export function createBrandChrome(host: {
  readonly changed: () => void;
  readonly translate: () => EditorTranslate | undefined;
}) {
  const stack: { readonly brands: readonly DocxBrand[] }[] = [];
  const list = (): readonly DocxBrand[] => stack.at(-1)?.brands ?? [];
  const requests: BrandRequests = {
    list,
    refusal() {
      if (list().length > 0) return null;
      const translated = host.translate()?.('brand.disabled.noBrands');
      const reason =
        translated && translated !== 'brand.disabled.noBrands' ? translated : NO_BRANDS;
      return { ok: false, code: 'unsupported', reason };
    },
  };
  return {
    requests,
    /** Register a brand list; the returned function removes it once. */
    register(options: BrandChromeOptions): () => void {
      const entry = { brands: Object.freeze([...(options?.brands ?? [])]) };
      stack.push(entry);
      host.changed();
      let disposed = false;
      return () => {
        if (disposed) return;
        disposed = true;
        const index = stack.indexOf(entry);
        if (index >= 0) stack.splice(index, 1);
        host.changed();
      };
    },
  };
}

/** Make a facade's brand list reachable from `brandRequestsOf`. */
export function bindBrandRequests(editor: object, requests: BrandRequests): void {
  requestsByEditor.set(editor, requests);
}

/** The brand list of a facade, or null for an editor that has none. */
export function brandRequestsOf(editor: object): BrandRequests | null {
  return requestsByEditor.get(editor) ?? null;
}

/** The `design.brand` control's state, with the same shape as every other toolbar state. */
export interface BrandControlState {
  readonly id: 'design.brand';
  readonly enabled: boolean;
  readonly disabledReason: string | null;
  readonly active: false;
  /** The id of the brand the document carries; absent for none. */
  readonly value?: string;
}

function documentBrandId(editor: Editor): string | null {
  const surface = (editor as { readonly surface?: PaginatedSurface | null }).surface;
  return surface ? readPackageBrandId(surface.session.currentPackage()) : null;
}

/**
 * Whether the `design.brand` control can apply a brand: the engine would accept a brand write
 * (not in view mode), and a brand list is registered. The engine's refusal comes first.
 */
export function brandControlState(editor: Editor): BrandControlState {
  const refuse = (reason: string): BrandControlState => ({
    id: 'design.brand',
    enabled: false,
    disabledReason: reason,
    active: false,
  });
  const allowed = editor.can({ type: 'applyBrand', brand: null });
  if (!allowed.ok) return refuse(allowed.reason);
  const requests = brandRequestsOf(editor);
  const refused = requests ? requests.refusal() : null;
  if (!requests) return refuse(NO_BRANDS);
  if (refused && !refused.ok) return refuse(refused.reason);
  const value = documentBrandId(editor);
  return {
    id: 'design.brand',
    enabled: true,
    disabledReason: null,
    active: false,
    ...(value !== null ? { value } : {}),
  };
}

/**
 * Run the `design.brand` control with a picked brand id, or `''` (or null) for **None**. Null for other
 * slots.
 */
export function runBrandControl(
  editor: Editor,
  id: ChromeSlotId,
  value: unknown
): ExecResult | null {
  if (id !== 'design.brand') return null;
  const state = brandControlState(editor);
  if (!state.enabled)
    return { ok: false, code: 'unsupported', reason: state.disabledReason ?? NO_BRANDS };
  if (value !== null && typeof value !== 'string')
    return { ok: false, code: 'invalidArgs', reason: "pick a brand id, or '' for none" };
  const brand =
    value === null || value === ''
      ? null
      : (brandRequestsOf(editor)?.list() ?? []).find((b) => b.id === value);
  if (brand === undefined)
    return { ok: false, code: 'notFound', reason: `no brand with the id '${String(value)}'` };
  const command = { type: 'applyBrand', brand } as const;
  const allowed = editor.can(command);
  if (!allowed.ok) return { ok: false, code: allowed.code, reason: allowed.reason };
  return editor.exec(command);
}
