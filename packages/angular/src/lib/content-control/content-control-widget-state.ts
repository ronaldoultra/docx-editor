import { computed, inject, linkedSignal, type Signal, type TemplateRef } from '@angular/core';
import {
  CONTENT_CONTROL_PICTURE_ACCEPT,
  calendarDateFromText,
  calendarDateText,
  calendarMonth,
  createContentControlListNavigation,
  isoDateOf,
  parseIsoDate,
  shiftMonth,
  type CalendarMonth,
  type ContentControlListNavigation,
  type ContentControlWidgetSession,
} from '@docx-editor.dev/core/editor';
import { DEFAULT_IMAGE_RESOURCE_LIMITS } from '@docx-editor.dev/core/store';
import { injectEditorState } from '../editor-state';

/** One entry of a drop-down list or combo box control. @public */
export interface ContentControlWidgetEntry {
  readonly displayText: string;
  readonly value: string;
}

/**
 * The draft state of a content control value popup.
 *
 * Read it with `injectContentControlWidget()` inside `<docx-editor-content-control-widget>`.
 * `value` is the draft. `apply()` commits it through the session, and the engine validates it.
 * The calendar members drive the date picker: `calendar` is the month in view, built for the
 * session's locale.
 *
 * @public
 */
export interface ContentControlWidgetState {
  readonly session: Signal<ContentControlWidgetSession>;
  readonly kind: Signal<ContentControlWidgetSession['kind']>;
  readonly items: Signal<readonly ContentControlWidgetEntry[]>;
  /** The draft value. */
  readonly value: Signal<string>;
  setValue(value: string): void;
  /** True while the engine takes a write for this control. */
  readonly isEnabled: Signal<boolean>;
  /** True when the engine refused the last value. */
  readonly refused: Signal<boolean>;
  /** Commit the draft, or `value`. Returns `false` when the engine refused it. */
  apply(value?: string): boolean;
  /** Close the popup without a write. */
  cancel(): void;
  /** The month in view. */
  readonly calendar: Signal<CalendarMonth>;
  previousMonth(): void;
  nextMonth(): void;
  /** Commit one calendar day (`YYYY-MM-DD`). */
  selectDay(iso: string): boolean;
  /** Commit the current local date. */
  selectToday(): boolean;
  /** The day that gets the keyboard focus after the grid renders, if any. */
  readonly focusIso: Signal<string | null>;
  /** Move the keyboard focus to a day. The calendar turns to its month when necessary. */
  focusDay(iso: string): void;
  /** The numeric regional date entry, separate from the ISO value. */
  readonly dateText: Signal<string>;
  setDateText(text: string): void;
  /** Commit the regional date entry. Returns `false` when it is not a date. */
  applyDateText(): boolean;
  /** Show a month without a commit. `month` is zero-based, and `year` is 100 to 9999. */
  showMonth(year: number, month: number): void;
  /** The id that the combo box input and the list share. */
  readonly listId: string;
  /** The typeahead and roving focus of the list. */
  readonly listNavigation: ContentControlListNavigation;
  /** Picture sessions: the image types that `replaceImage` takes, as a file input `accept`. */
  readonly accept: string;
  /**
   * Picture sessions: replace the control's image with a file or its bytes. The engine checks
   * the format and the size. Resolves `false`, and sets `refused`, when the engine declines it
   * or the session is not a picture session.
   */
  replaceImage(source: Blob | Uint8Array): Promise<boolean>;
}

/**
 * The state that the parts inside `<docx-editor-content-control-widget>` read. The component
 * provides it.
 *
 * @internal
 */
export abstract class DocxContentControlWidgetHost {
  abstract readonly widget: ContentControlWidgetState;
  /** The packaged template of the part `name`, or `null` before the first render. */
  abstract partTemplate(name: string): TemplateRef<unknown> | null;
}

/**
 * The draft state of the enclosing `<docx-editor-content-control-widget>`. Call it in an
 * injection context inside the widget, for example in a component that you project into it.
 *
 * @example
 * ```ts
 * readonly widget = injectContentControlWidget();
 * ```
 *
 * @public
 */
export function injectContentControlWidget(): ContentControlWidgetState {
  const host = inject(DocxContentControlWidgetHost, { optional: true });
  if (!host) {
    throw new Error(
      'injectContentControlWidget() must be called inside <docx-editor-content-control-widget>.'
    );
  }
  return host.widget;
}

function initialValue(session: ContentControlWidgetSession): string {
  if (session.kind !== 'date') return session.value;
  return parseIsoDate(session.value) ? session.value.slice(0, 10) : '';
}

function initialView(session: ContentControlWidgetSession): { year: number; month: number } {
  const start = (session.kind === 'date' ? parseIsoDate(session.value) : null) ?? new Date();
  return { year: start.getFullYear(), month: start.getMonth() };
}

let nextListId = 0;

/**
 * Build the draft state over `session`. Each new session resets the draft. Call it in an
 * injection context.
 *
 * @internal
 */
export function createContentControlWidgetState(
  session: Signal<ContentControlWidgetSession>
): ContentControlWidgetState {
  const listId = `docx-cc-list-${++nextListId}`;
  const value = linkedSignal(() => initialValue(session()));
  const refused = linkedSignal<ContentControlWidgetSession, boolean>({
    source: session,
    computation: () => false,
  });
  const dateText = linkedSignal(() => calendarDateText(session().value, session().locale));
  const focusIso = linkedSignal<ContentControlWidgetSession, string | null>({
    source: session,
    computation: () => null,
  });
  const view = linkedSignal(() => initialView(session()));
  // A new session can carry a new locale, so the typeahead collation follows it. The public
  // member stays one object that delegates.
  const navigation = computed(() => createContentControlListNavigation(session().locale));
  const listNavigation: ContentControlListNavigation = {
    keyDown: (event, root) => navigation().keyDown(event, root),
    reset: () => navigation().reset(),
  };
  const isEnabled = injectEditorState(() => session().canApply());
  const apply = (next?: string): boolean => {
    const accepted = session().apply(next ?? value());
    refused.set(!accepted);
    return accepted;
  };
  const calendar = computed(() => {
    const current = session();
    return calendarMonth(view().year, view().month, {
      locale: current.locale,
      selected: current.kind === 'date' ? current.value : null,
    });
  });
  const turn = (delta: 1 | -1) => {
    view.set(shiftMonth(view().year, view().month, delta));
    focusIso.set(null);
  };
  return {
    session,
    kind: computed(() => session().kind),
    items: computed(() => session().items),
    value: value.asReadonly(),
    setValue: (next) => value.set(next),
    isEnabled,
    refused: refused.asReadonly(),
    apply,
    cancel: () => session().cancel(),
    calendar,
    previousMonth: () => turn(-1),
    nextMonth: () => turn(1),
    selectDay: (iso) => apply(iso),
    selectToday: () => apply(isoDateOf(new Date())),
    focusIso: focusIso.asReadonly(),
    focusDay: (iso) => {
      const date = parseIsoDate(iso);
      if (!date) return;
      view.set({ year: date.getFullYear(), month: date.getMonth() });
      focusIso.set(isoDateOf(date));
    },
    dateText: dateText.asReadonly(),
    setDateText: (text) => {
      dateText.set(text);
      refused.set(false);
    },
    applyDateText: () => {
      const iso = calendarDateFromText(dateText(), session().locale);
      if (!iso) {
        refused.set(true);
        return false;
      }
      return apply(iso);
    },
    showMonth: (year, month) => {
      const valid =
        Number.isInteger(year) &&
        year >= 100 &&
        year <= 9999 &&
        Number.isInteger(month) &&
        month >= 0 &&
        month <= 11;
      if (!valid) return;
      view.set({ year, month });
      focusIso.set(null);
    },
    listId,
    listNavigation,
    accept: CONTENT_CONTROL_PICTURE_ACCEPT,
    replaceImage: async (source) => {
      const current = session();
      if (!current.replaceImage) {
        refused.set(true);
        return false;
      }
      try {
        const size = source instanceof Uint8Array ? source.byteLength : source.size;
        if (!current.canApply() || size > DEFAULT_IMAGE_RESOURCE_LIMITS.maxEncodedBytes) {
          refused.set(true);
          return false;
        }
        const bytes =
          source instanceof Uint8Array ? source : new Uint8Array(await source.arrayBuffer());
        const accepted = await current.replaceImage(bytes);
        refused.set(!accepted);
        return accepted;
      } catch {
        refused.set(true);
        return false;
      }
    },
  };
}
