// The part of each `shape.*` and `chart.*` slot, and `docx-editor-pane-sections`, which renders
// the sections of a pane (`PANE_SECTIONS`) from those parts. The packaged panes are this
// component and nothing more. A host renders it in its own popover or drawer, or renders the
// parts one by one. The Vue twin is `packages/vue/src/editor/objects/pane-sections.tsx`.

import { NgComponentOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  computed,
  input,
  type Signal,
  type Type,
} from '@angular/core';
import {
  paneSections,
  type EditorPaneId,
  type PaneSection,
  type PaneSectionId,
} from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import { DocxEditorChartDataComponent } from './chart-data.component';
import {
  DocxEditorChartAxesComponent,
  DocxEditorChartCategoryAxisTitleComponent,
  DocxEditorChartDataLabelsComponent,
  DocxEditorChartGridlinesComponent,
  DocxEditorChartLegendComponent,
  DocxEditorChartSeriesColorsComponent,
  DocxEditorChartTitleComponent,
  DocxEditorChartTypeComponent,
  DocxEditorChartValueAxisTitleComponent,
} from './chart-parts.component';
import { DOCX_OBJECT_CONTROL_VARIANT, type ObjectSlotId } from './object-control';
import {
  DocxEditorShapeFillComponent,
  DocxEditorShapeFillTransparencyComponent,
  DocxEditorShapeOutlineColorComponent,
  DocxEditorShapeOutlineDashComponent,
  DocxEditorShapeOutlineWidthComponent,
} from './shape-parts.component';

/** The packaged part of each shape and chart slot. @public */
export const OBJECT_SLOT_PARTS: Readonly<Record<ObjectSlotId, Type<unknown>>> = {
  'shape.fill': DocxEditorShapeFillComponent,
  'shape.fillTransparency': DocxEditorShapeFillTransparencyComponent,
  'shape.outlineColor': DocxEditorShapeOutlineColorComponent,
  'shape.outlineWidth': DocxEditorShapeOutlineWidthComponent,
  'shape.outlineDash': DocxEditorShapeOutlineDashComponent,
  'chart.type': DocxEditorChartTypeComponent,
  'chart.title': DocxEditorChartTitleComponent,
  'chart.legend': DocxEditorChartLegendComponent,
  'chart.dataLabels': DocxEditorChartDataLabelsComponent,
  'chart.axes': DocxEditorChartAxesComponent,
  'chart.gridlines': DocxEditorChartGridlinesComponent,
  'chart.categoryAxisTitle': DocxEditorChartCategoryAxisTitleComponent,
  'chart.valueAxisTitle': DocxEditorChartValueAxisTitleComponent,
  'chart.seriesColor': DocxEditorChartSeriesColorsComponent,
  'chart.data': DocxEditorChartDataComponent,
};

/** The inputs of `docx-editor-pane-sections`. @public */
export interface DocxEditorPaneSectionsProps<P extends EditorPaneId = EditorPaneId> {
  /** The pane whose sections to render: `shape` or `chart`. */
  pane: P;
  /** Only these sections, by id (`fill` and `outline`; `type`, `elements`, `colors`, and `data`); default all. */
  sections?: readonly PaneSectionId<P>[];
  /** Leaves out sections; the Chart pane leaves out the format sections of a chart it cannot read. */
  filter?: (section: PaneSection<P>) => boolean;
}

/** One section as the pane sections render it. @internal */
export interface PaneSectionView {
  readonly id: string;
  readonly title: string | null;
  readonly parts: readonly { readonly slot: string; readonly part: Type<unknown> }[];
}

/**
 * The sections of a pane, each a heading over its slot parts. The parts render as fields, also
 * inside a toolbar.
 *
 * @example
 * ```html
 * <docx-editor-pane-sections pane="chart" [sections]="['type', 'elements']" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-pane-sections',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [NgComponentOutlet],
  providers: [{ provide: DOCX_OBJECT_CONTROL_VARIANT, useValue: 'field' }],
  host: { style: 'display: contents' },
  template: `@for (section of view(); track section.id) {
    <section
      class="docx-chart-pane__section"
      [attr.data-section]="section.id"
      [attr.aria-label]="section.title"
    >
      @if (section.title) {
        <h3 class="docx-chart-pane__title">{{ section.title }}</h3>
      }
      @for (entry of section.parts; track entry.slot) {
        <ng-container [ngComponentOutlet]="entry.part" />
      }
    </section>
  }`,
})
export class DocxEditorPaneSectionsComponent {
  /** The pane whose sections to render: `shape` or `chart`. */
  readonly pane = input.required<EditorPaneId>();
  /** Only these sections, by id; default all. */
  readonly sections = input<readonly PaneSectionId[] | undefined>(undefined);
  /** Leaves out sections. */
  readonly filter = input<((section: PaneSection) => boolean) | undefined>(undefined);

  private readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly view = computed((): readonly PaneSectionView[] => {
    const t = this.t();
    const only = this.sections();
    const filter = this.filter();
    return paneSections(this.pane())
      .filter((section) => (!only || only.includes(section.id)) && (!filter || filter(section)))
      .map((section) => ({
        id: section.id,
        title: section.labelKey ? t(section.labelKey as TranslationKey) : null,
        parts: section.slots.flatMap((slot) => {
          const part = OBJECT_SLOT_PARTS[slot as ObjectSlotId];
          return part ? [{ slot, part }] : [];
        }),
      }));
  });
}
