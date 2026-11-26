// The external-refresh write guard, and the surface's write-refusal reasons it is the home of:
// the refresh sentence and the placeholder for a write that refused without saying why.

import type { PaginatedSurface } from './paginated-surface-contract.ts';

/** Why a write is refused while an external document refresh holds the guard. */
export const REFRESH_WRITE_REFUSAL = 'An external document refresh is in progress.';
/** What the surface records for a write that refused without saying why. */
export const UNEXPLAINED_WRITE_REFUSAL = 'rejected';

const guarded = new WeakSet<HTMLElement>();
const compositions = new WeakMap<PaginatedSurface, () => boolean>();
/** Whether the refresh guard refuses writes to the editor in `container`. */
export const refreshWriteBlocked = (container: HTMLElement): boolean => guarded.has(container);
export function setRefreshWriteGuard(container: HTMLElement, blocked: boolean): void {
  if (blocked) guarded.add(container);
  else guarded.delete(container);
}
export function registerRefreshComposition(surface: PaginatedSurface, read: () => boolean): void {
  compositions.set(surface, read);
}
export const refreshCompositionActive = (surface: PaginatedSurface): boolean =>
  compositions.get(surface)?.() ?? false;

/** The refusal of a command while the refresh guard blocks writes to `container`, or null. */
export const writeBlockRefusal = (
  container: HTMLElement | null | undefined
): { readonly ok: false; readonly code: 'unsupported'; readonly reason: string } | null =>
  container && refreshWriteBlocked(container)
    ? { ok: false, code: 'unsupported', reason: REFRESH_WRITE_REFUSAL }
    : null;
