// Can-before-exec helpers for arbitrary table commands, for callers that hold the surface or
// the editor rather than a chrome slot.

import type {
  Editor,
  EditorCommand,
  EditorExecOptions,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { tableCommandState } from './docx-editor-derive.ts';
import type { ToolbarCommandState } from './toolbar-commands.ts';

/**
 * Enabled state for a table command when the caller holds the paginated surface.
 *
 * Uses the same planner-backed `tableCommandState` as `Editor.can`/`gateTableCommand`.
 * Chrome slot mapping for table controls is Task 9 — this helper is the shared
 * can-before-exec seam for arbitrary table commands.
 *
 * @public
 */
export function tableCommandToolbarState(
  surface: PaginatedSurface | null,
  command: EditorCommand
): Pick<ToolbarCommandState, 'enabled' | 'disabledReason'> {
  if (!surface) return { enabled: false, disabledReason: 'editor is not ready' };
  const state = tableCommandState(command, surface);
  return state.can.ok
    ? { enabled: true, disabledReason: null }
    : { enabled: false, disabledReason: state.can.reason };
}

/**
 * Run a table command: planner-backed `can` first, then `exec` only when allowed.
 *
 * @public
 */
export function runTableCommand(
  editor: Editor | null,
  command: EditorCommand,
  options?: EditorExecOptions
): ExecResult {
  if (!editor) return { ok: false, code: 'unsupported', reason: 'editor is not ready' };
  const allowed = editor.can(command, options);
  if (!allowed.ok) return { ok: false, code: allowed.code, reason: allowed.reason };
  return editor.exec(command, options);
}
