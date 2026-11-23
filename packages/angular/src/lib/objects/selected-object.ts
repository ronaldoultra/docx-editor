// `injectSelectedChart` and `injectSelectedShape`: the selected chart and shape, for a host's
// own chart and Format shape controls. The reads and the commands come from core
// (`selected-chart.ts`, `selected-shape.ts`). The Vue twins are `useSelectedChart` and
// `useSelectedShape`.

import { NgZone, computed, inject, untracked, type Signal } from '@angular/core';
import type { EditorSnapshot, ExecResult } from '@docx-editor.dev/core/contracts/editor';
import {
  editSelectedChartData,
  editSelectedShape,
  execSelectedChart,
  execSelectedShape,
  readSelectedChart,
  readSelectedShape,
  sameSelectedShape,
  type ChartData,
  type ChartFormat,
  type ChartPaneChange,
  type SelectedChartCommand,
  type SelectedChartState,
  type SelectedShapeCommand,
  type ShapeFormatState,
  type ShapePaneChange,
} from '@docx-editor.dev/core/editor';
import { localizeDisabledReason } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

/** What {@link injectSelectedChart} returns. @public */
export interface SelectedChartSignals {
  /** The selected chart, or null when no single chart is selected. */
  readonly chart: Signal<SelectedChartState | null>;
  /** The categories and series, or null when there is no chart or they cannot be read. */
  readonly data: Signal<ChartData | null>;
  /** The type, elements, and colors, or null when there is no chart or they cannot be read. */
  readonly format: Signal<ChartFormat | null>;
  /** Why `data` or `format` is null for a selected chart, translated. */
  readonly readReason: Signal<string | null>;
  /** Whether a `setChartData` command can run now. */
  readonly canEditData: Signal<boolean>;
  /** Whether `setChartType`, `setChartFormat`, and `setChartColor` can run now. */
  readonly canEditFormat: Signal<boolean>;
  /** Why the data cannot change, translated, or null when it can. */
  readonly dataDisabledReason: Signal<string | null>;
  /** Why the type and elements cannot change, translated, or null when they can. */
  readonly formatDisabledReason: Signal<string | null>;
  /**
   * Run a chart edit on the selected chart, as `editor.exec` does, without the
   * `drawingNodeId`: `execute({ type: 'setChartType', chartType: 'line' })`.
   */
  readonly execute: (command: SelectedChartCommand) => ExecResult;
  /**
   * Apply one checked data change, as the packaged pane does: `editData({ type: 'value',
   * series: 0, category: 1, text: '4.5' })`. Text that is not a number refuses, with the
   * reason as a translation key. One undo step.
   */
  readonly editData: (change: ChartPaneChange) => ExecResult;
}

const selectChart = (snapshot: EditorSnapshot) => snapshot.chart;
const selectEditable = (snapshot: EditorSnapshot) => snapshot.editable;
const selectMode = (snapshot: EditorSnapshot) => snapshot.editingMode;
const selectImage = (snapshot: EditorSnapshot) => snapshot.image;

/**
 * The selected chart, its data and format, whether each can change, and `execute` for the
 * chart commands. Use it under an editor root to build a chart pane of your own. Call it in an
 * injection context.
 *
 * @public
 */
export function injectSelectedChart(): SelectedChartSignals {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const { t } = injectTranslation();
  const chart = injectEditorState(selectChart);
  const editable = injectEditorState(selectEditable);
  const editingMode = injectEditorState(selectMode);
  const view = computed(() => {
    const instance = editor();
    const current = chart();
    const options = { editable: editable(), editingMode: editingMode() };
    return untracked(() => readSelectedChart(instance, current, options));
  });
  const run = <T>(action: () => T): T => zone.runOutsideAngular(action);
  return {
    chart: computed(() => view().chart),
    data: computed(() => view().data),
    format: computed(() => view().format),
    readReason: computed(() => localizeDisabledReason(view().readReason, t())),
    canEditData: computed(() => view().canEditData),
    canEditFormat: computed(() => view().canEditFormat),
    dataDisabledReason: computed(() => localizeDisabledReason(view().dataDisabledReason, t())),
    formatDisabledReason: computed(() => localizeDisabledReason(view().formatDisabledReason, t())),
    execute: (command) =>
      run(() => execSelectedChart(untracked(editor), untracked(chart), command)),
    editData: (change) =>
      run(() => editSelectedChartData(untracked(editor), untracked(chart), change)),
  };
}

/** What {@link injectSelectedShape} returns. @public */
export interface SelectedShapeSignals {
  /** The drawing node id of the selected shape, text box, line, or group, or null. */
  readonly drawingNodeId: Signal<string | null>;
  /** The shape selected inside the group by a second press, or null. */
  readonly memberId: Signal<string | null>;
  /** The fill and outline, or null when no shape with a fill or outline is selected. */
  readonly format: Signal<ShapeFormatState | null>;
  /** Whether `setShapeFill` can run now. */
  readonly canEditFill: Signal<boolean>;
  /** Whether the transparency of a solid fill can change now. */
  readonly canEditTransparency: Signal<boolean>;
  /** Whether `setShapeOutline` can run now. */
  readonly canEditOutline: Signal<boolean>;
  /** Why the fill cannot change, translated, or null when it can. */
  readonly fillDisabledReason: Signal<string | null>;
  /** Why the transparency cannot change, translated, or null when it can. */
  readonly transparencyDisabledReason: Signal<string | null>;
  /** Why the outline cannot change, translated, or null when it can. */
  readonly outlineDisabledReason: Signal<string | null>;
  /**
   * Run a fill or outline edit on the selected shape, as `editor.exec` does, without the
   * `drawingNodeId`. A refusal's reason is translated.
   */
  readonly execute: (command: SelectedShapeCommand) => ExecResult;
  /**
   * Apply one checked change, as the packaged pane does: `edit({ type: 'fillColor',
   * color: 'accent1' })`. Text the pane cannot read refuses with a translated reason. One undo
   * step.
   */
  readonly edit: (change: ShapePaneChange) => ExecResult;
}

/**
 * The selected shape, its fill and outline, whether each can change, and `execute` for the
 * shape commands. It reads the shape on every editor change, because protection, locks, and
 * collaboration change what the engine allows. Every refusal reason it returns is translated.
 * Call it in an injection context.
 *
 * @public
 */
export function injectSelectedShape(): SelectedShapeSignals {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const { t } = injectTranslation();
  const view = injectEditorState(
    (snapshot: EditorSnapshot) => untracked(() => readSelectedShape(editor(), snapshot.image)),
    sameSelectedShape
  );
  const image = injectEditorState(selectImage);
  const localized = (result: ExecResult): ExecResult =>
    result.ok
      ? result
      : { ...result, reason: localizeDisabledReason(result.reason, untracked(t)) ?? result.reason };
  return {
    drawingNodeId: computed(() => view().drawingNodeId),
    memberId: computed(() => view().memberId),
    format: computed(() => view().format),
    canEditFill: computed(() => view().canEditFill),
    canEditTransparency: computed(() => view().canEditTransparency),
    canEditOutline: computed(() => view().canEditOutline),
    fillDisabledReason: computed(() => localizeDisabledReason(view().fillDisabledReason, t())),
    transparencyDisabledReason: computed(() =>
      localizeDisabledReason(view().transparencyDisabledReason, t())
    ),
    outlineDisabledReason: computed(() =>
      localizeDisabledReason(view().outlineDisabledReason, t())
    ),
    execute: (command) =>
      zone.runOutsideAngular(() =>
        localized(execSelectedShape(untracked(editor), untracked(image), command))
      ),
    edit: (change) =>
      zone.runOutsideAngular(() =>
        localized(editSelectedShape(untracked(editor), untracked(image), change))
      ),
  };
}
