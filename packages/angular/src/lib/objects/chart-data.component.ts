// The data editor of the selected chart (`chart.data`): the categories (or X values) and one
// card for each series with its name and a value for each category. A field applies on Enter or
// blur, and each add or remove applies at once, each as one undo step. The checks come from core
// (`chartPaneCommand`). The Vue twin is `packages/vue/src/editor/objects/chart-data-part.tsx`;
// both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  computed,
  inject,
  linkedSignal,
  signal,
  viewChild,
} from '@angular/core';
import {
  chartPaneDraftContinues,
  chartPaneDraftKey,
  chartRowFocusAfterRemove,
  chartValueText,
  nextChartCategoryLabel,
  type ChartData,
  type ChartPaneChange,
} from '@docx-editor.dev/core/editor';
import { DELETE_PATHS } from '../context-menu/context-menu-icons';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { DocxChartFieldComponent } from './chart-field.component';
import { injectObjectSlot, type UseObjectControlReturn } from './object-control';
import { DocxObjectPart } from './object-part';
import { injectSelectedChart, type SelectedChartSignals } from './selected-object';

/** The draft scope: the reset count moves when the chart's shape changes. */
interface DraftScope {
  readonly key: string;
  readonly reset: number;
}

/**
 * The categories and series of the selected chart, or why they cannot change.
 *
 * @public
 */
@Component({
  selector: 'docx-chart-data',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChartFieldComponent, DocxChromeIconComponent],
  templateUrl: './chart-data.component.html',
})
export class DocxEditorChartDataComponent extends DocxObjectPart {
  static readonly docxSlot = 'chart.data';

  private readonly injector = inject(Injector);
  private readonly root = viewChild<ElementRef<HTMLElement>>('root');
  private readonly slot = injectObjectSlot('chart.data');
  /** @internal */
  protected readonly selected: SelectedChartSignals = injectSelectedChart();
  /** @internal */
  protected readonly control: UseObjectControlReturn<'chart.data'> = this.slot.control;
  /** @internal */
  protected readonly deletePaths: readonly string[] = DELETE_PATHS;
  /** @internal */
  protected readonly refusal = signal<string | null>(null);
  /** @internal */
  protected readonly open = signal<ReadonlySet<number>>(new Set([0]));
  /** @internal */
  protected readonly disabled = computed(() => !this.control.isEnabled());
  private readonly scopeKey = computed(() => {
    const data = this.selected.data();
    const id = this.selected.chart()?.drawingNodeId ?? '';
    return { key: data ? chartPaneDraftKey(id, data) : id, data };
  });
  private readonly draftScope = linkedSignal<{ key: string; data: ChartData | null }, DraftScope>({
    source: this.scopeKey,
    computation: (source, previous) => {
      const before = previous?.value ?? { key: '', reset: 0 };
      if (source.key === before.key) return before;
      const continues =
        before.key !== '' && source.data && chartPaneDraftContinues(before.key, source.key);
      return { key: source.key, reset: before.reset + (continues ? 0 : 1) };
    },
  });
  /** @internal */
  protected readonly draftKey = computed(() => String(this.draftScope().reset));
  /** @internal */
  protected readonly workbookNote = computed(() => {
    const workbook = this.selected.data()?.workbook;
    const t = this.translate();
    if (workbook === 'kept') return t('chart.data.workbookKept');
    if (workbook === 'external') return t('chart.data.workbookExternal');
    return null;
  });

  /** Applies one field change: null when it applied, else the reason. @internal */
  protected readonly apply = (change: ChartPaneChange): string | null => {
    const reason = this.slot.apply(change);
    if (reason === null) this.refusal.set(null);
    return reason;
  };

  /** @internal */
  protected readonly valueText: (value: number | null | undefined) => string = chartValueText;

  /** @internal */
  protected labelCommit(category: number): (text: string) => string | null {
    return (text) => this.apply({ type: 'label', category, text });
  }

  /** @internal */
  protected seriesNameCommit(series: number): (text: string) => string | null {
    return (text) => this.apply({ type: 'seriesName', series, text });
  }

  /** @internal */
  protected valueCommit(series: number, category: number): (text: string) => string | null {
    return (text) => this.apply({ type: 'value', series, category, text });
  }

  /** @internal */
  protected setOpen(index: number, isOpen: boolean): void {
    const current = this.open();
    if (current.has(index) === isOpen) return;
    const next = new Set(current);
    if (isOpen) next.add(index);
    else next.delete(index);
    this.open.set(next);
  }

  /** @internal */
  protected addCategory(data: ChartData): void {
    const at = data.categories.length;
    const label = nextChartCategoryLabel(
      data,
      this.translate()('chart.sample.category', { number: at + 1 })
    );
    if (this.run({ type: 'addCategory', label })) {
      this.focusLater(`.docx-chart-pane__list [data-row="${at}"]`, true);
    }
  }

  /** @internal */
  protected removeCategory(data: ChartData, index: number): void {
    const count = data.categories.length;
    if (this.run({ type: 'removeCategory', category: index })) {
      this.focusLater(
        `.docx-chart-pane__list [data-row="${chartRowFocusAfterRemove(index, count)}"]`
      );
    }
  }

  /** @internal */
  protected addSeries(data: ChartData): void {
    const at = data.series.length;
    const name = this.translate()('chart.sample.series', { number: at + 1 });
    if (this.run({ type: 'addSeries', name })) {
      this.setOpen(at, true);
      // The new series' name, so the reader can name it at once.
      this.focusLater(
        `.docx-chart-pane__summary[data-series="${at}"] + .docx-chart-pane__card-body input`,
        true
      );
    }
  }

  /** @internal */
  protected removeSeries(data: ChartData, index: number): void {
    const count = data.series.length;
    if (this.run({ type: 'removeSeries', series: index })) {
      this.focusLater(
        `.docx-chart-pane__summary[data-series="${chartRowFocusAfterRemove(index, count)}"]`
      );
    }
  }

  /** Applies an add or a remove; the part announces a refusal, as no field shows it. */
  private run(change: ChartPaneChange): boolean {
    const reason = this.slot.apply(change);
    this.refusal.set(reason);
    return reason === null;
  }

  /**
   * Move the focus after the part renders the changed chart, as the row it names is new.
   * `selectText` selects a new row's sample name, so the reader types the real one over it.
   */
  private focusLater(selector: string, selectText = false): void {
    afterNextRender(
      () => {
        const target = this.root()?.nativeElement.querySelector<HTMLElement>(selector);
        if (!target) return;
        target.focus();
        if (selectText && 'select' in target) (target as HTMLInputElement).select();
      },
      { injector: this.injector }
    );
  }
}
