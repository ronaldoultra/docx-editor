// The Chart pane and the Format shape pane: arrangements of the chart and shape parts
// (`PANE_SECTIONS`). Edit chart and Format shape move the focus to the pane's first field,
// wherever the host shows the pane. A pane holds no editing logic: each part runs its own slot.
// The Vue twins are `packages/vue/src/editor/charts/ChartPane.tsx` and
// `packages/vue/src/editor/shapes/ShapePane.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  NgZone,
  afterNextRender,
  computed,
  effect,
  inject,
  input,
  untracked,
  type Signal,
} from '@angular/core';
import {
  focusChartPane,
  listenPaneRequests,
  takePaneRequestFor,
  type EditorPaneId,
  type PaneSection,
} from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectOwnScopeClassName } from '../color-mode';
import { DOCX_EDITOR_SCOPED, injectDocxEditor } from '../context';
import { injectTranslation } from '../i18n';
import { DocxEditorPaneSectionsComponent } from './pane-sections.component';
import {
  injectSelectedChart,
  injectSelectedShape,
  type SelectedChartSignals,
  type SelectedShapeSignals,
} from './selected-object';

/** The inputs of the Chart pane. @public */
export interface DocxEditorChartPaneProps {
  /** A class name added to the pane. */
  className?: string;
}

/** The inputs of the Format shape pane. @public */
export interface DocxEditorShapePaneProps {
  /** A class name added to the pane. */
  className?: string;
}

/**
 * Take the focus requests of one pane: a pending one when the pane mounts, and each later one.
 * A host that mounts the pane for the request mounts it after the request.
 */
function injectPaneFocus(pane: EditorPaneId): void {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const injector = inject(Injector);
  const host: HTMLElement = inject(ElementRef).nativeElement;
  const focusSoon = () => afterNextRender(() => focusChartPane(host), { injector });
  effect((onCleanup) => {
    const instance = editor();
    if (!instance) return;
    untracked(() => {
      if (takePaneRequestFor(instance, pane)?.focus) focusSoon();
      const stop = zone.runOutsideAngular(() =>
        listenPaneRequests(
          instance,
          () => {
            if (takePaneRequestFor(instance, pane)?.focus) zone.run(focusSoon);
          },
          { panes: [pane] }
        )
      );
      onCleanup(stop);
    });
  });
}

/**
 * The type, elements, and colors of the selected chart, then its data; or why it shows none.
 *
 * @example
 * ```html
 * <div docxEditorChartPane></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxEditorChartPane]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxEditorPaneSectionsComponent],
  providers: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  host: {
    '[class]': 'hostClass()',
    '[attr.data-chart-version]': "selected.chart()?.version ?? ''",
  },
  template: `@if (selected.chart(); as chart) {
      @if (!selected.format()) {
        <div class="docx-chart-pane__empty">
          <p class="docx-chart-pane__empty-title">{{ t()('chart.pane.notEditableTitle') }}</p>
          <p class="docx-chart-pane__empty-body">
            {{ selected.formatDisabledReason() ?? selected.readReason() ?? '' }}
          </p>
        </div>
      }
      @for (id of [chart.drawingNodeId]; track id) {
        <docx-editor-pane-sections pane="chart" [filter]="filter" />
      }
    } @else {
      <div class="docx-chart-pane__empty">
        <p class="docx-chart-pane__empty-title">{{ t()('chart.pane.emptyTitle') }}</p>
        <p class="docx-chart-pane__empty-body">{{ t()('chart.pane.emptyBody') }}</p>
      </div>
    }`,
})
export class DocxEditorChartPaneComponent {
  /** A class name added to the pane. */
  readonly className = input<string | undefined>(undefined);

  private readonly scope = injectOwnScopeClassName();
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly selected: SelectedChartSignals = injectSelectedChart();
  /** @internal */
  protected readonly hostClass = computed(
    () => `${this.scope()}${['docx-chart-pane', this.className()].filter(Boolean).join(' ')}`
  );
  /** The data section always; the format sections only for a chart the pane can read. @internal */
  protected readonly filter = (section: PaneSection): boolean =>
    section.id === 'data' || this.selected.format() !== null;

  constructor() {
    injectPaneFocus('chart');
  }
}

/**
 * The fill and outline of the selected shape, or why the pane shows none.
 *
 * @example
 * ```html
 * <div docxEditorShapePane></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxEditorShapePane]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxEditorPaneSectionsComponent],
  providers: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  host: {
    '[class]': 'hostClass()',
    '[attr.data-shape]': "shown() ? shape.drawingNodeId() : ''",
  },
  template: `@if (shown()) {
      @for (key of [draftKey()]; track key) {
        <docx-editor-pane-sections pane="shape" />
      }
      @if (shape.format()?.outline?.visible === null) {
        <p class="docx-chart-pane__note">{{ t()('shape.pane.mixedOutline') }}</p>
      }
    } @else {
      <div class="docx-chart-pane__empty">
        <p class="docx-chart-pane__empty-title">{{ t()('shape.pane.emptyTitle') }}</p>
        <p class="docx-chart-pane__empty-body">{{ t()('shape.pane.emptyBody') }}</p>
      </div>
    }`,
})
export class DocxEditorShapePaneComponent {
  /** A class name added to the pane. */
  readonly className = input<string | undefined>(undefined);

  private readonly scope = injectOwnScopeClassName();
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly shape: SelectedShapeSignals = injectSelectedShape();
  /** @internal */
  protected readonly hostClass = computed(
    () =>
      `${this.scope()}${['docx-chart-pane', 'docx-shape-pane', this.className()].filter(Boolean).join(' ')}`
  );
  /** @internal */
  protected readonly shown = computed(
    () => this.shape.format() !== null && this.shape.drawingNodeId() !== null
  );
  /** Parts keep unsaved text per shape: a group, or one shape in it. @internal */
  protected readonly draftKey = computed(
    () => this.shape.memberId() ?? this.shape.drawingNodeId() ?? ''
  );

  constructor() {
    injectPaneFocus('shape');
  }
}
