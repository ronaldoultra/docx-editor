// Host chrome for the report template designer: the UI behind the `report.*` controls
// (`report-template-designer` §5.1).
//
// A press of a report control runs no engine command. Each designer action needs a data path
// first, and only the designer UI can supply one: a field picker, a list picker, a condition
// picker. Preview is a switch that the designer owns. So a report control asks the registered
// designer chrome to act, the same way `text.link` asks the link UI to open.
//
// The enabled state still comes from the engine. A control is enabled only while a designer
// is registered and the engine would accept the write that the action ends in, at the current
// selection. A list needs blocks or table rows, so `report.wrapList` is disabled with a reason
// for a selection inside one paragraph, before the click. A list table goes at a caret, so
// `report.insertListTable` is disabled for a range.
//
// The registration lives on the editor, not on a surface: chrome mounts after the editor
// exists, and a document that reloads must keep it.

import type {
  CanResult,
  Editor,
  EditorCommand,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import type { ChromeSlotId } from './chrome-controls.ts';
import { createChromeHandlerStack } from './chrome-handler-stack.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';
import { wrapLevelOf } from './template-designer-wrap.ts';

/**
 * The slots of the `report` chrome group.
 *
 * @public
 */
export type ReportChromeSlotId =
  | 'report.insertField'
  | 'report.insertListTable'
  | 'report.wrapList'
  | 'report.wrapCondition'
  | 'report.wrapImage'
  | 'report.preview';

/**
 * The designer UI that the `report.*` controls ask to act.
 *
 * @public
 */
export interface ReportChromeHandlers {
  /**
   * Called when a person presses an enabled report control. The designer then opens its field
   * picker for `report.insertField`, its path picker for a wrap, its list table dialog for
   * `report.insertListTable`, or the preview for `report.preview`.
   */
  readonly onRequest?: (slot: ReportChromeSlotId) => void;
}

/** The refusal while no designer is registered. `disabledReason.noReportDesigner` translates it. */
export const NO_REPORT_DESIGNER = 'no report designer is open';

/** The refusal of `report.wrapList` for text inside one paragraph; the designer gives the same. */
export const LIST_NEEDS_BLOCKS = 'a list wraps blocks or table rows';

/** The refusal of `report.insertListTable` for a range selection. */
export const LIST_TABLE_AT_CARET = 'a list table goes at the caret';

/** What the `report.*` controls ask of the registered designer chrome. */
export interface ReportRequests {
  /** Whether a designer is registered to act on a report control. */
  readonly canOpen: () => boolean;
  /** Ask the registered designer to act on a slot; false when none is registered. */
  readonly open: (slot: ReportChromeSlotId) => boolean;
}

const REPORT_SLOTS: ReadonlySet<string> = new Set<ReportChromeSlotId>([
  'report.insertField',
  'report.insertListTable',
  'report.wrapList',
  'report.wrapCondition',
  'report.wrapImage',
  'report.preview',
]);

/** Whether a slot is one of the `report` group. */
export function isReportChromeSlot(id: ChromeSlotId): id is ReportChromeSlotId {
  return REPORT_SLOTS.has(id);
}

// Keyed by facade, so the toolbar can reach the requests without a member on the public
// instance type.
const requestsByEditor = new WeakMap<object, ReportRequests>();

/** The designer chrome registry of one editor. The last live registration answers. */
export function createReportChrome(changed: (() => void) | undefined) {
  const stack = createChromeHandlerStack<ReportChromeHandlers>({});
  const canOpen = (): boolean => stack.current().onRequest !== undefined;
  const requests: ReportRequests = {
    canOpen,
    open(slot) {
      const request = stack.current().onRequest;
      request?.(slot);
      return request !== undefined;
    },
  };
  return {
    requests,
    /** Register the designer chrome; the returned function removes it once. */
    register(handlers: ReportChromeHandlers): () => void {
      const dispose = stack.push(handlers);
      changed?.();
      let disposed = false;
      return () => {
        if (disposed) return;
        disposed = true;
        dispose();
        changed?.();
      };
    },
  };
}

/** Make a facade's report requests reachable from `reportRequestsOf`. */
export function bindReportRequests(editor: object, requests: ReportRequests): void {
  requestsByEditor.set(editor, requests);
}

/** The report requests of a facade, or null for an editor that has none. */
export function reportRequestsOf(editor: object): ReportRequests | null {
  return requestsByEditor.get(editor) ?? null;
}

/** The state of one `report.*` control, with the same shape as every other toolbar state. */
export interface ReportControlState {
  readonly id: ReportChromeSlotId;
  readonly enabled: boolean;
  readonly disabledReason: string | null;
  readonly active: false;
}

/** The probe tag: a well-formed marker tag. The probe never runs, so the path is a placeholder. */
const PROBE_TAG = 'dx:field:probe';

function surfaceOf(editor: Editor): PaginatedSurface | null {
  return (editor as { readonly surface?: PaginatedSurface | null }).surface ?? null;
}

/** The command that a wrap of the live selection ends in, or a refusal before the engine. */
function wrapProbe(
  surface: PaginatedSurface,
  list: boolean
): { ok: true; command: EditorCommand } | { ok: false; reason: string } {
  const selection = surface.state().selection;
  const part = partOfNodeId(surface.session, selection.head.paragraphId);
  if (!part) return { ok: false, reason: 'the selection is not in a story' };
  const level = wrapLevelOf(part, selection);
  if (!level.ok) return { ok: false, reason: level.reason };
  if (level.level === 'inline') {
    if (list) return { ok: false, reason: LIST_NEEDS_BLOCKS };
    return {
      ok: true,
      command: { type: 'insertContentControl', subtype: 'richText', tag: PROBE_TAG },
    };
  }
  const type = level.level === 'rows' ? 'wrapRowsInContentControl' : 'wrapBlocksInContentControl';
  return { ok: true, command: { type, tag: PROBE_TAG } };
}

/**
 * Whether a `report.*` control can act: a designer is registered, a document is open, and the
 * engine would accept the write of the action at the selection. Null for other slots.
 */
export function reportControlState(editor: Editor, id: ChromeSlotId): ReportControlState | null {
  if (!isReportChromeSlot(id)) return null;
  const refuse = (reason: string): ReportControlState => ({
    id,
    enabled: false,
    disabledReason: reason,
    active: false,
  });
  if (!reportRequestsOf(editor)?.canOpen()) return refuse(NO_REPORT_DESIGNER);
  const surface = surfaceOf(editor);
  if (!surface) return refuse('no document is open');
  let command: EditorCommand | null = null;
  if (id === 'report.insertField') {
    command = { type: 'insertContentControl', subtype: 'plainText', tag: PROBE_TAG };
  } else if (id === 'report.wrapImage') {
    command = { type: 'insertContentControl', subtype: 'picture', tag: PROBE_TAG };
  } else if (id === 'report.insertListTable') {
    const { anchor, head } = surface.state().selection;
    if (anchor.paragraphId !== head.paragraphId || anchor.offset !== head.offset) {
      return refuse(LIST_TABLE_AT_CARET);
    }
    // The engine's own Insert > Table rule: the story, the mode, and the locks at the caret.
    command = { type: 'insertTable', rows: 1, cols: 1 };
  } else if (id === 'report.wrapList' || id === 'report.wrapCondition') {
    const probe = wrapProbe(surface, id === 'report.wrapList');
    if (!probe.ok) return refuse(probe.reason);
    command = probe.command;
  }
  // Preview writes nothing to the design document, so it needs only a designer and a document.
  const judged: CanResult = command ? editor.can(command) : { ok: true };
  return judged.ok
    ? { id, enabled: true, disabledReason: null, active: false }
    : refuse(judged.reason);
}

/**
 * Run a `report.*` control: the state first, then the designer's request. Null for other
 * slots. Nothing in the document changes until the designer completes the action.
 */
export function runReportControl(editor: Editor, id: ChromeSlotId): ExecResult | null {
  const state = reportControlState(editor, id);
  if (!state) return null;
  if (!state.enabled) {
    return { ok: false, code: 'unsupported', reason: state.disabledReason ?? NO_REPORT_DESIGNER };
  }
  return reportRequestsOf(editor)?.open(state.id)
    ? { ok: true, changed: false }
    : { ok: false, code: 'unsupported', reason: NO_REPORT_DESIGNER };
}
