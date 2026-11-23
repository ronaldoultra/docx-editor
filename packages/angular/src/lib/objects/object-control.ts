// The building blocks of the shape and chart parts: `injectObjectControl`, which binds one
// `shape.*` or `chart.*` slot to its live state, the variant token, and the inputs every part
// takes. A part works in a toolbar, a menu, a popover, a drawer, or a pane. The `field` variant
// shows a visible label and the disabled reason under the control. The `compact` variant keeps
// the label for screen readers only and puts the reason in the tooltip, for a toolbar. Enabled
// state, the disabled reason, and the value come only from `toolbarCommandState`. A change runs
// `runToolbarCommand`. The Vue twin is `packages/vue/src/editor/objects/object-controls.tsx`.

import { InjectionToken, NgZone, computed, inject, untracked, type Signal } from '@angular/core';
import type { EditorExecOptions, ExecResult } from '@docx-editor.dev/core/contracts/editor';
import {
  CHROME_GROUPS,
  chartSlotIsToggle,
  chromeSlotId,
  objectSlotOptions,
  objectSlotValue,
  runToolbarCommand,
  toolbarCommandState,
  type ChromeSlotId,
  type ObjectSlotReadValueMap,
  type ObjectSlotValueMap,
  type ObjectToggleSlotId,
  type ToolbarCommandState,
} from '@docx-editor.dev/core/editor';
import { localizeDisabledReason, type TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

/** A `shape.*` or `chart.*` slot. @public */
export type ObjectSlotId = keyof ObjectSlotValueMap;

/** How a part renders: with a visible label (`field`), or as a toolbar control (`compact`). @public */
export type ObjectControlVariant = 'field' | 'compact';

/**
 * The variant a part takes when its own `variant` input is absent. The toolbar provides
 * `compact`, so a part in the toolbar renders as a toolbar control. The default is `field`.
 *
 * @public
 */
export const DOCX_OBJECT_CONTROL_VARIANT = new InjectionToken<ObjectControlVariant>(
  'DOCX_OBJECT_CONTROL_VARIANT',
  { factory: () => 'field' }
);

/**
 * The inputs every shape and chart part takes. Angular hosts set `class` on the part element,
 * which renders no box of its own, so `className` puts classes on the control.
 *
 * @public
 */
export interface ObjectControlProps {
  /** A class name added to the control's root. */
  className?: string;
  /** Replaces the label, which defaults to the slot's translated name. */
  label?: string;
  /** Default `field`, or `compact` inside the toolbar. */
  variant?: ObjectControlVariant;
  /** Renders nothing, so a toolbar override can remove the slot. */
  hidden?: boolean;
}

/**
 * The inputs of a part whose control is a button: the color parts and the toggle parts.
 *
 * @public
 */
export interface ObjectButtonPartProps extends ObjectControlProps {
  /** Replaces the slot's icon in the compact variant: SVG path data in the `0 -960 960 960` box. */
  icon?: readonly string[];
}

/** What {@link injectObjectControl} returns for every slot. @public */
export interface ObjectControlState<K extends ObjectSlotId> {
  readonly slotId: K;
  /** The slot's translated name. */
  readonly label: Signal<string>;
  /**
   * The value the object shows now, typed for the slot, or null when nothing is selected, the
   * object shows several values, or the slot has no single value (`chart.seriesColor`,
   * `chart.data`).
   */
  readonly value: Signal<ObjectSlotReadValueMap[K] | null>;
  /** The values a list slot offers, in list order; empty for other slots. */
  readonly options: Signal<readonly ObjectSlotValueMap[K][]>;
  /** Whether a toggle is on, or whether the object shows the property. */
  readonly isActive: Signal<boolean>;
  readonly isEnabled: Signal<boolean>;
  /** Why the control is disabled, translated, or null. */
  readonly disabledReason: Signal<string | null>;
  /** Run the slot with `value`, as `runToolbarCommand` does. */
  readonly execute: (value: ObjectSlotValueMap[K], options?: EditorExecOptions) => ExecResult;
}

/** The member a toggle slot adds: a run with no value turns the element on or off. @public */
export interface ObjectToggleControl {
  readonly toggle: (options?: EditorExecOptions) => ExecResult;
}

/**
 * What {@link injectObjectControl} returns: the state and `execute`, and `toggle` for the
 * toggle slots (`chart.dataLabels`, `chart.axes`, `chart.gridlines`).
 *
 * @public
 */
export type UseObjectControlReturn<K extends ObjectSlotId> = ObjectControlState<K> &
  (K extends ObjectToggleSlotId ? ObjectToggleControl : unknown);

const sameState = (a: ToolbarCommandState, b: ToolbarCommandState): boolean =>
  a.value === b.value &&
  a.enabled === b.enabled &&
  a.active === b.active &&
  a.disabledReason === b.disabledReason;

const LABEL_KEYS = new Map<string, string>(
  CHROME_GROUPS.flatMap((group) =>
    group.controls.map((control) => [chromeSlotId(group, control), control.labelKey] as const)
  )
);
const ICONS = new Map<string, readonly string[] | null>(
  CHROME_GROUPS.flatMap((group) =>
    group.controls.map((control) => [chromeSlotId(group, control), control.paths] as const)
  )
);

/** The registry icon of an object slot, or an empty list. @internal */
export function objectSlotIcon(slotId: ObjectSlotId): readonly string[] {
  return ICONS.get(slotId) ?? [];
}

/** What the parts read: the public control, the value as text, and a run with its refusal. @internal */
export interface ObjectSlotBinding<K extends ObjectSlotId> {
  readonly control: UseObjectControlReturn<K>;
  /** The value as the toolbar state carries it, or empty text. */
  readonly text: Signal<string>;
  /** Run the slot with any value it reads, as `runToolbarCommand` does. */
  readonly run: (value: unknown, options?: EditorExecOptions) => ExecResult;
  /** Run the slot with any value it reads; the refusal translated, or null when it applied. */
  readonly apply: (value: unknown) => string | null;
}

/**
 * The binding of one slot, shared by `injectObjectControl` and the parts. A part passes a
 * function, because its slot input has no value before the first change detection. Call it in
 * an injection context.
 *
 * @internal
 */
export function injectObjectSlot<K extends ObjectSlotId>(
  slot: K | (() => K)
): ObjectSlotBinding<K> {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const { t } = injectTranslation();
  const current = typeof slot === 'function' ? slot : () => slot;
  const state = injectEditorState(() => {
    const id = current();
    const instance = editor();
    // A state read can flush pending input, so it runs outside the reactive context.
    return untracked(() => toolbarCommandState(instance, id));
  }, sameState);
  const run = (value: unknown, options?: EditorExecOptions): ExecResult =>
    zone.runOutsideAngular(() =>
      runToolbarCommand(
        untracked(editor),
        untracked(current) as ChromeSlotId as never,
        value as never,
        options
      )
    );
  const control = {
    get slotId() {
      return untracked(current);
    },
    label: computed(() => t()((LABEL_KEYS.get(current()) ?? current()) as TranslationKey)),
    value: computed(() => objectSlotValue(current(), state().value)),
    options: computed(() => objectSlotOptions(current())),
    isActive: computed(() => state().active),
    isEnabled: computed(() => state().enabled),
    disabledReason: computed(() => localizeDisabledReason(state().disabledReason, t())),
    execute: (value: ObjectSlotValueMap[K], options?: EditorExecOptions) => run(value, options),
  };
  if (typeof slot === 'string' && chartSlotIsToggle(slot)) {
    Object.assign(control, {
      toggle: (options?: EditorExecOptions) => run(undefined, options),
    });
  }
  return {
    control: control as unknown as UseObjectControlReturn<K>,
    text: computed(() => state().value ?? ''),
    run,
    apply: (value: unknown) => {
      const result = run(value);
      return result.ok ? null : (localizeDisabledReason(result.reason, untracked(t)) ?? '');
    },
  };
}

/**
 * Bind one `shape.*` or `chart.*` slot: its typed value, the values a list offers, the enabled
 * state, the translated reason, and `execute`. Toggle slots also get `toggle`. Use it to build a
 * control that the packaged parts do not cover. Call it in an injection context.
 *
 * @example
 * ```ts
 * readonly width = injectObjectControl('shape.outlineWidth');
 * // this.width.value() is a number or null; this.width.execute(2.25) sets it.
 * ```
 *
 * @public
 */
export function injectObjectControl<K extends ObjectSlotId>(slotId: K): UseObjectControlReturn<K> {
  return injectObjectSlot(slotId).control;
}
