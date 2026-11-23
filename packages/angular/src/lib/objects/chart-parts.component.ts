// The chart parts: one exported control for each `chart.*` slot. Each works alone, in a host's
// toolbar, popover, drawer, or pane, and the Chart pane is an arrangement of them
// (`PANE_SECTIONS.chart`). The data editor is in `chart-data.component.ts`. The Vue twin is
// `packages/vue/src/editor/objects/chart-parts.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  computed,
  input,
  signal,
  type Signal,
} from '@angular/core';
import {
  CHART_LEGEND_CHOICES,
  CHART_TYPE_CHOICES,
  chartAxisTitleLabels,
  chartColorPick,
  chartPickHex,
  chartSeriesNote,
  chartTypeChangeNote,
  chartTypeHint,
  chartTypeLabelKey,
  colorPickLabel,
  documentThemeHexes,
  type ChartFormat,
  type ColorPick,
} from '@docx-editor.dev/core/editor';
import type { TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import {
  DocxColorPickerComponent,
  DocxColorPickerContentComponent,
  DocxColorPickerTriggerComponent,
} from './color-picker.component';
import type { ObjectButtonPartProps, ObjectControlProps } from './object-control';
import {
  DocxObjectChoiceControlComponent,
  DocxObjectFrame,
  DocxObjectTextControlComponent,
  DocxObjectToggleControlComponent,
} from './object-controls.component';
import { DocxObjectButtonPart, DocxObjectPart } from './object-part';
import { injectSelectedChart } from './selected-object';
import { popupId } from '../toolbar/toolbar-popup';

/** The inputs of a chart part. @public */
export type ChartPartProps = ObjectControlProps;

/** The inputs of a chart toggle part: it also takes `icon`. @public */
export type ChartTogglePartProps = ObjectButtonPartProps;

/** The inputs of the series colors part. @public */
export interface ChartSeriesColorsProps extends ChartPartProps {
  /** Shows the color of this series (or pie point) only. */
  index?: number;
}

/** The most color fields the series colors part shows: a pie chart can have thousands of points. */
const MAX_COLOR_FIELDS = 100;

/**
 * The chart type (`chart.type`). A field notes when a type change drops colors or axis titles,
 * and when a pie chart shows only its first series.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-type',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectChoiceControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectChoiceControl
      slotId="chart.type"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [options]="options()"
      [other]="translate()('chart.types.other')"
      (applied)="onApplied($event)"
    >
      @if (!compact()) {
        <div role="status" class="docx-chart-pane__status">
          @for (key of notes(); track key) {
            <p class="docx-chart-pane__note">{{ translate()(key) }}</p>
          }
        </div>
      }
    </div>
  }`,
})
export class DocxEditorChartTypeComponent extends DocxObjectPart {
  static readonly docxSlot = 'chart.type';

  private readonly selected = injectSelectedChart();
  private readonly note = signal<{ id: string; before: ChartFormat } | null>(null);
  private readonly id = computed(() => this.selected.chart()?.drawingNodeId ?? '');
  /** @internal */
  protected readonly options: Signal<readonly (readonly [string, string])[]> = computed(() => {
    const translate = this.translate();
    return CHART_TYPE_CHOICES.map((type) => [type, translate(chartTypeLabelKey(type))] as const);
  });
  /** @internal */
  protected readonly notes = computed(() => {
    const format = this.selected.format();
    if (!format || this.compact()) return [];
    const current = this.note();
    const id = this.id();
    const changed =
      current && current.id === id ? chartTypeChangeNote(current.before, format) : null;
    return [
      current?.id === id ? changed : chartTypeHint(format),
      chartSeriesNote(format, this.selected.data()?.series.length ?? 0),
    ].filter((key): key is NonNullable<typeof key> => key !== null);
  });

  /** @internal */
  protected onApplied(refusal: string | null): void {
    const format = this.selected.format();
    if (refusal === null && format) this.note.set({ id: this.id(), before: format });
  }
}

/**
 * The title field of the chart title part: a Title check box and, while it is on, the title
 * text.
 *
 * @internal
 */
@Component({
  selector: 'div[docxObjectChartTitleField]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectTextControlComponent],
  template: `<label class="docx-dialog__checkbox-row">
      <input
        #box
        type="checkbox"
        [checked]="frameActive()"
        [disabled]="!enabled()"
        [attr.aria-describedby]="reason() !== null ? reasonId : null"
        (change)="toggleTitle(box.checked)"
      />{{ t()('chart.format.showTitle') }}
    </label>
    @if (frameActive()) {
      <div class="docx-chart-pane__sub">
        <div
          docxObjectTextControl
          slotId="chart.title"
          variant="field"
          [label]="label()"
          [draftKey]="draftKey()"
        ></div>
      </div>
    }
    @if (reason() !== null) {
      <p class="docx-chart-pane__note" [id]="reasonId">{{ reason() }}</p>
    }`,
})
export class DocxObjectChartTitleFieldComponent extends DocxObjectFrame<'chart.title'> {
  readonly slotId: Signal<'chart.title'> = signal('chart.title');
  /** Keeps unsaved text per chart. */
  readonly draftKey = input.required<string>();
  /** @internal */
  protected override readonly frameActive = computed(() => this.binding.control.isActive());

  /** @internal */
  protected toggleTitle(on: boolean): void {
    this.binding.apply(on ? this.t()('chart.format.defaultTitle') : null);
  }
}

/**
 * The chart title (`chart.title`). A field shows a Title check box and, while it is on, the
 * title text. A toolbar shows the text field alone, where empty text removes the title.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-title',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectTextControlComponent, DocxObjectChartTitleFieldComponent],
  template: `@if (!hidden()) {
    @if (compact()) {
      <div
        docxObjectTextControl
        slotId="chart.title"
        variant="compact"
        [className]="className()"
        [label]="label()"
        [draftKey]="draftKey()"
      ></div>
    } @else {
      <div
        docxObjectChartTitleField
        variant="field"
        [className]="className()"
        [label]="label()"
        [draftKey]="draftKey()"
      ></div>
    }
  }`,
})
export class DocxEditorChartTitleComponent extends DocxObjectPart {
  static readonly docxSlot = 'chart.title';

  private readonly selected = injectSelectedChart();
  /** @internal */
  protected readonly draftKey = computed(() => this.selected.chart()?.drawingNodeId ?? '');
}

/**
 * Where the legend sits, or none (`chart.legend`).
 *
 * @public
 */
@Component({
  selector: 'docx-chart-legend',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectChoiceControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectChoiceControl
      slotId="chart.legend"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [options]="options()"
    ></div>
  }`,
})
export class DocxEditorChartLegendComponent extends DocxObjectPart {
  static readonly docxSlot = 'chart.legend';

  /** @internal */
  protected readonly options: Signal<readonly (readonly [string, string])[]> = computed(() => {
    const translate = this.translate();
    return CHART_LEGEND_CHOICES.map(
      (value) => [value, translate(`chart.format.legendPositions.${value}`)] as const
    );
  });
}

const TOGGLE = `@if (!hidden() && shown()) {
    <div
      docxObjectToggleControl
      [slotId]="slot"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [icon]="icon()"
    ></div>
  }`;

/**
 * Whether each point shows its value (`chart.dataLabels`).
 *
 * @public
 */
@Component({
  selector: 'docx-chart-data-labels',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectToggleControlComponent],
  template: TOGGLE,
})
export class DocxEditorChartDataLabelsComponent extends DocxObjectButtonPart {
  static readonly docxSlot = 'chart.dataLabels';
  /** @internal */
  protected readonly slot = 'chart.dataLabels' as const;
  /** @internal */
  protected readonly shown = computed(() => true);
}

/**
 * Whether the chart shows its axes (`chart.axes`). Nothing for a chart with no axes.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-axes',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectToggleControlComponent],
  template: TOGGLE,
})
export class DocxEditorChartAxesComponent extends DocxObjectButtonPart {
  static readonly docxSlot = 'chart.axes';
  /** @internal */
  protected readonly slot = 'chart.axes' as const;

  private readonly selected = injectSelectedChart();
  /** @internal */
  protected readonly shown = computed(() => this.selected.format()?.axes !== null);
}

/**
 * Whether the value axis shows major gridlines (`chart.gridlines`). Nothing for a chart with no
 * axes.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-gridlines',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectToggleControlComponent],
  template: TOGGLE,
})
export class DocxEditorChartGridlinesComponent extends DocxObjectButtonPart {
  static readonly docxSlot = 'chart.gridlines';
  /** @internal */
  protected readonly slot = 'chart.gridlines' as const;

  private readonly selected = injectSelectedChart();
  /** @internal */
  protected readonly shown = computed(() => this.selected.format()?.axes !== null);
}

const AXIS_TITLE = `@if (!hidden() && hasAxes()) {
    <div
      docxObjectTextControl
      [slotId]="slot"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="axisLabel()"
      [draftKey]="draftKey()"
      [helpId]="compact() ? undefined : helpId"
    ></div>
    @if (!compact()) {
      <p class="docx-chart-pane__note" [id]="helpId">
        {{ translate()('chart.format.axisTitleHelp') }}
      </p>
    }
  }`;

/** One axis title; X and Y for a scatter chart. Empty text removes the title. @internal */
@Directive()
export abstract class DocxChartAxisTitlePart extends DocxObjectPart {
  protected abstract readonly axis: 'category' | 'value';
  private readonly selected = injectSelectedChart();
  /** @internal */
  protected readonly helpId = popupId('chart-axis-help');
  /** @internal */
  protected readonly hasAxes = computed(() => this.selected.format()?.axes !== null);
  /** @internal */
  protected readonly draftKey = computed(() => this.selected.chart()?.drawingNodeId ?? '');
  /** @internal */
  protected readonly axisLabel = computed(() => {
    const own = this.label();
    if (own) return own;
    const format = this.selected.format();
    const labels = format ? chartAxisTitleLabels(format) : null;
    if (!labels) return undefined;
    return this.translate()(this.axis === 'category' ? labels.category : labels.value);
  });
}

/**
 * The category (or X) axis title (`chart.categoryAxisTitle`).
 *
 * @public
 */
@Component({
  selector: 'docx-chart-category-axis-title',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectTextControlComponent],
  template: AXIS_TITLE,
})
export class DocxEditorChartCategoryAxisTitleComponent extends DocxChartAxisTitlePart {
  static readonly docxSlot = 'chart.categoryAxisTitle';
  /** @internal */
  protected readonly axis = 'category';
  /** @internal */
  protected readonly slot = 'chart.categoryAxisTitle' as const;
}

/**
 * The value (or Y) axis title (`chart.valueAxisTitle`).
 *
 * @public
 */
@Component({
  selector: 'docx-chart-value-axis-title',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectTextControlComponent],
  template: AXIS_TITLE,
})
export class DocxEditorChartValueAxisTitleComponent extends DocxChartAxisTitlePart {
  static readonly docxSlot = 'chart.valueAxisTitle';
  /** @internal */
  protected readonly axis = 'value';
  /** @internal */
  protected readonly slot = 'chart.valueAxisTitle' as const;
}

/** One color entry of the series colors part. */
interface SeriesColorEntry {
  readonly index: number;
  readonly name: string;
  readonly pick: ColorPick;
  readonly automaticHex: string;
  readonly label: string;
  readonly summary: string;
  readonly openLabel: string;
}

/** The frame of the series colors part. @internal */
@Component({
  selector: 'div[docxObjectSeriesColors]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxColorPickerComponent,
    DocxColorPickerTriggerComponent,
    DocxColorPickerContentComponent,
  ],
  template: `@if (refusal(); as text) {
      <p class="docx-chart-pane__error" role="alert">{{ text }}</p>
    }
    @for (entry of entries(); track entry.index) {
      <div
        docxColorPicker
        noColor="auto"
        [value]="entry.pick"
        [automaticHex]="entry.automaticHex"
        [themeHexes]="hexes()"
        [disabled]="!enabled()"
        (pick)="choose(entry.index, $event)"
      >
        @if (!compact()) {
          <span class="docx-chart-pane__label" aria-hidden="true">{{ entry.name }}</span>
        }
        <button
          docxColorPickerTrigger
          [attr.aria-label]="entry.label"
          [attr.title]="compact() ? entry.label : null"
          [attr.aria-describedby]="describedBy()"
        >
          @if (!compact()) {
            <span class="docx-color-picker__summary docx-shape-pane__summary">{{
              entry.summary
            }}</span>
          }
        </button>
        <docx-color-picker-content [ariaLabel]="entry.openLabel" />
      </div>
    }
    @if (reason() !== null && !compact()) {
      <p class="docx-chart-pane__note" [id]="reasonId">{{ reason() }}</p>
    }`,
})
export class DocxObjectSeriesColorsComponent extends DocxObjectFrame<'chart.seriesColor'> {
  readonly slotId: Signal<'chart.seriesColor'> = signal('chart.seriesColor');
  /** Shows the entry at this index only. */
  readonly index = input<number | undefined>(undefined);

  private readonly editor = injectDocxEditor();
  private readonly selected = injectSelectedChart();
  /** @internal */
  protected readonly refusal = signal<string | null>(null);
  /** @internal */
  protected readonly hexes = computed(() =>
    documentThemeHexes(this.editor()?.getDocumentThemeColors())
  );
  /** @internal */
  protected readonly entries = computed((): readonly SeriesColorEntry[] => {
    const t = this.t();
    const translate = (key: string, params?: Record<string, string | number>) =>
      t(key as TranslationKey, params);
    const hexes = this.hexes();
    const only = this.index();
    const own = this.label();
    return (this.selected.format()?.colors ?? [])
      .slice(0, MAX_COLOR_FIELDS)
      .map((entry, index) => ({ entry, index }))
      .filter(({ index }) => only === undefined || only === index)
      .map(({ entry, index }) => {
        const name = entry.name || t('chart.data.unnamed');
        const pick = chartColorPick(entry);
        return {
          index,
          name,
          pick,
          automaticHex: chartPickHex('auto', hexes, entry.automatic),
          label: own ?? t('chart.format.seriesColor', { name }),
          summary: colorPickLabel(pick, translate),
          openLabel: t('chart.format.openColors', { name }),
        };
      });
  });

  /** @internal */
  protected choose(index: number, next: ColorPick | 'none'): void {
    this.refusal.set(
      this.binding.apply({ index, color: (next === 'none' ? 'auto' : next) as ColorPick })
    );
  }
}

/**
 * The color of each series, or of each point of a pie chart (`chart.seriesColor`): one shared
 * color picker for each entry, with Automatic. `index` shows one entry only.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-series-colors',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectSeriesColorsComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectSeriesColors
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [index]="index()"
    ></div>
  }`,
})
export class DocxEditorChartSeriesColorsComponent extends DocxObjectPart {
  static readonly docxSlot = 'chart.seriesColor';

  /** Shows the entry at this index only. */
  readonly index = input<number | undefined>(undefined);
}
