// Insert > Chart as a toolbar dropdown: the chart types of `CHART_INSERT_CHOICES`. A pick
// inserts the chart at the caret, selects it, and asks the host to show the Chart pane
// without the focus (`runToolbarCommand` on `insert.chart`). The Vue twin is
// `packages/vue/src/editor/charts/ChartInsert.tsx`.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  computed,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  CHART_INSERT_CHOICES,
  chartTypeIconPaths,
  chartTypeLabelKey,
  chartsRenderable,
  type ChartType,
} from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectEditorValueCommand, type EditorValueCommandState } from '../editor-command';
import { injectTranslation } from '../i18n';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { DOCX_TOOLBAR_PLACEMENT, injectToolbarLabel } from '../toolbar/toolbar-context';
import { injectPopupDismiss, popupId } from '../toolbar/toolbar-popup';
import { chromeControlForSlot, guardToolbarMousedown } from '../toolbar/toolbar-registry';

/**
 * Insert chart (`insert.chart`): a button that opens a menu with one item for each chart type.
 * A pick inserts the chart at the caret, selects it, and asks for the Chart pane. In the "⋯"
 * panel, the button is a whole row, and the menu opens in the panel, which stays open.
 *
 * Content of the element replaces the trigger's icon in the toolbar. Without a chart renderer
 * (`chartsRenderable`), the part renders nothing.
 *
 * @example
 * ```html
 * <div docxToolbarChartInsert></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxToolbarChartInsert]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: { class: 'docx-toolbar__chart-insert' },
  template: `@if (renderable) {
    <button
      #trigger
      type="button"
      data-slot="insert.chart"
      aria-haspopup="menu"
      [class]="triggerClass()"
      [disabled]="!command.isEnabled()"
      [attr.data-disabled]="command.isEnabled() ? null : ''"
      [attr.aria-expanded]="open()"
      [attr.aria-controls]="open() ? menuId : null"
      [attr.aria-label]="text()"
      [attr.title]="command.disabledReason() ?? text()"
      (mousedown)="guard($event)"
      (click)="open.set(!open())"
    >
      @if (panel) {
        <span class="docx-toolbar__more-command-icon" aria-hidden="true">
          @if (paths; as icon) {
            <svg [docxChromeIcon]="icon"></svg>
          }
        </span>
        <span class="docx-toolbar__more-command-label">{{ text() }}</span>
      } @else {
        <ng-content>
          @if (paths; as icon) {
            <svg [docxChromeIcon]="icon"></svg>
          }
        </ng-content>
      }
    </button>
    @if (open()) {
      <div
        role="menu"
        class="docx-toolbar__image-wrap-menu docx-toolbar__chart-insert-menu"
        [id]="menuId"
        [attr.aria-label]="text()"
        (mousedown)="$event.stopPropagation()"
      >
        @for (type of choices; track type) {
          <button
            type="button"
            role="menuitem"
            class="docx-toolbar__image-wrap-item"
            [attr.data-value]="type"
            [attr.aria-label]="t()('chart.insertType', { type: t()(labelOf(type)) })"
            (mousedown)="guard($event)"
            (click)="choose(type)"
          >
            <svg [docxChromeIcon]="iconOf(type)"></svg>
            <span>{{ t()(labelOf(type)) }}</span>
          </button>
        }
      </div>
    }
  }`,
})
export class DocxToolbarChartInsertComponent {
  /** Extra classes for the trigger. */
  readonly className = input<string | undefined>(undefined);

  private readonly host: HTMLElement = inject(ElementRef).nativeElement;
  private readonly trigger = viewChild<ElementRef<HTMLButtonElement>>('trigger');
  private readonly label = injectToolbarLabel();

  /**
   * Without a chart renderer (`chartsRenderable`), the part renders nothing: the pages would
   * show the chart as a placeholder. TODO(charts): remove the gate with a renderer in `core`.
   * @internal
   */
  protected readonly renderable: boolean = chartsRenderable();
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly command: EditorValueCommandState<ChartType> =
    injectEditorValueCommand('insert.chart');
  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly triggerClass: Signal<string> = computed(() => {
    const base = this.panel ? 'docx-toolbar__more-command' : 'docx-toolbar__button';
    const extra = this.className();
    return `${base} docx-toolbar__chart-insert-trigger${extra ? ` ${extra}` : ''}`;
  });
  /** @internal */
  protected readonly choices: readonly ChartType[] = CHART_INSERT_CHOICES;
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly menuId = popupId('chart-insert');
  /** @internal */
  protected readonly paths = chromeControlForSlot('insert.chart')?.paths ?? null;
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()(chromeControlForSlot('insert.chart')?.labelKey ?? 'chart.insert')
  );
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  constructor() {
    injectPopupDismiss({
      open: this.open,
      root: () => this.host,
      close: (fromInside) => {
        this.open.set(false);
        if (fromInside) this.trigger()?.nativeElement.focus();
      },
    });
  }

  /** @internal */
  protected iconOf(type: ChartType): readonly string[] {
    return chartTypeIconPaths(type);
  }

  /** @internal */
  protected labelOf(type: ChartType): TranslationKey {
    return chartTypeLabelKey(type);
  }

  /** @internal */
  protected choose(type: ChartType): void {
    this.open.set(false);
    if (untracked(this.command.isEnabled)) this.command.execute(type);
  }
}
