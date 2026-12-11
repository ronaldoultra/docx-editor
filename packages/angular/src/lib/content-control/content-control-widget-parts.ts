import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  ElementRef,
  Injector,
  TemplateRef,
  afterNextRender,
  booleanAttribute,
  computed,
  inject,
  input,
  type Signal,
} from '@angular/core';
import { calendarDateForKey, type CalendarDay } from '@docx-editor.dev/core/editor';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import {
  DocxContentControlWidgetHost,
  type ContentControlWidgetEntry,
  type ContentControlWidgetState,
} from './content-control-widget-state';

/**
 * The names of the parts of `<docx-editor-content-control-widget>`.
 *
 * @public
 */
export type ContentControlWidgetPartName =
  | 'calendar'
  | 'header'
  | 'previousMonth'
  | 'navigation'
  | 'month'
  | 'year'
  | 'nextMonth'
  | 'title'
  | 'weekdays'
  | 'grid'
  | 'today'
  | 'list'
  | 'input'
  | 'picture'
  | 'error'
  | 'footer'
  | 'apply'
  | 'cancel';

/** Keep the caret: a press inside the popup must not reach the pages. */
function stopPress(event: Event): void {
  event.stopPropagation();
}

/** The widget state of the enclosing popup. */
function injectWidget(): ContentControlWidgetState {
  return inject(DocxContentControlWidgetHost).widget;
}

/**
 * Replace or restyle one part of `<docx-editor-content-control-widget>`. Put the template inside
 * the widget. The part names are in {@link ContentControlWidgetPartName}.
 *
 * The template replaces the content of the part's element, and the element keeps its wiring.
 * `keepContent` keeps the packaged content and applies only `className`, `styles`, and
 * `attributes`. With `asChild`, the template replaces the element: put
 * `docxContentControlWidgetApply`, `docxContentControlWidgetCancel`,
 * `docxContentControlWidgetToday`, `docxContentControlWidgetPreviousMonth`, or
 * `docxContentControlWidgetNextMonth` on your element to wire it. The packaged class stays off
 * your element; `className` still reaches it.
 *
 * @example
 * ```html
 * <docx-editor-content-control-widget [session]="session()">
 *   <ng-template docxContentControlWidgetPart="list" className="brand-list" keepContent />
 *   <ng-template docxContentControlWidgetPart="cancel" asChild>
 *     <a href="#close" docxContentControlWidgetCancel>Close</a>
 *   </ng-template>
 * </docx-editor-content-control-widget>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxContentControlWidgetPart]' })
export class DocxContentControlWidgetPartDirective {
  /** The name of the part. */
  readonly docxContentControlWidgetPart = input.required<ContentControlWidgetPartName>();
  /** Classes to add to the part's element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles to add to the part's element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);
  /** Attributes for the part's element, such as `data-*`. The part's own wiring wins. */
  readonly attributes = input<Readonly<Record<string, string>> | undefined>(undefined);
  /** Remove the part. */
  readonly hidden = input(false, { transform: booleanAttribute });
  /** Render the template in the place of the part's element. */
  readonly asChild = input(false, { transform: booleanAttribute });
  /** Keep the packaged content and apply only the presentation inputs. */
  readonly keepContent = input(false, { transform: booleanAttribute });

  /** The template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/**
 * Render one packaged part in an arrangement of your own, inside a widget with
 * `[preset]="false"`. Part templates of the widget apply to it.
 *
 * @example
 * ```html
 * <docx-editor-content-control-widget [session]="session()" [preset]="false">
 *   <docx-editor-content-control-widget-part name="list" />
 *   <docx-editor-content-control-widget-part name="error" />
 * </docx-editor-content-control-widget>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-content-control-widget-part',
  imports: [NgTemplateOutlet],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `<ng-container [ngTemplateOutlet]="template()" />`,
})
export class DocxContentControlWidgetPartComponent {
  /** The name of the part to render. */
  readonly name = input.required<ContentControlWidgetPartName>();

  private readonly host = inject(DocxContentControlWidgetHost);
  /** @internal */
  protected readonly template: Signal<TemplateRef<unknown> | null> = computed(() =>
    this.host.partTemplate(this.name())
  );
}

/**
 * Wire an element as one calendar day: a press commits the date, and the arrow keys move the
 * focus through the grid.
 *
 * @public
 */
@Directive({
  selector: '[docxContentControlWidgetDay]',
  host: {
    'data-docx-part': 'day',
    role: 'gridcell',
    '[attr.data-iso]': 'day().iso',
    '[attr.tabindex]': 'focused() ? 0 : -1',
    '[attr.aria-label]': 'day().label',
    '[attr.aria-selected]': 'day().selected ? "true" : "false"',
    '[attr.aria-current]': 'day().today ? "date" : null',
    '[attr.data-selected]': 'day().selected ? "" : null',
    '[attr.data-today]': 'day().today ? "" : null',
    '[attr.data-other-month]': 'day().otherMonth ? "" : null',
    '[attr.disabled]': 'widget.isEnabled() ? null : ""',
    '(mousedown)': 'stop($event)',
    '(click)': 'widget.selectDay(day().iso)',
    '(keydown)': 'roam($event)',
  },
})
export class DocxContentControlWidgetDayDirective {
  /** The day of the cell. */
  readonly day = input.required<CalendarDay>({ alias: 'docxContentControlWidgetDay' });

  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  /** True for the one day of the grid that the Tab key reaches. @internal */
  protected readonly focused: Signal<boolean> = computed(() => {
    const days = this.widget.calendar().days;
    const focusIso = this.widget.focusIso();
    const target =
      days.find((cell) => cell.iso === focusIso) ??
      days.find((cell) => cell.selected) ??
      days.find((cell) => cell.today && !cell.otherMonth) ??
      days.find((cell) => !cell.otherMonth);
    return target?.iso === this.day().iso;
  });

  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }

  /** @internal */
  protected roam(event: KeyboardEvent): void {
    if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
    const next = calendarDateForKey(
      this.day().iso,
      event.key,
      this.widget.session().locale,
      event.shiftKey
    );
    if (!next) return;
    event.preventDefault();
    this.widget.focusDay(next);
  }
}

/** Wire an element as one entry of the list: a press commits its value. @public */
@Directive({
  selector: '[docxContentControlWidgetItem]',
  host: {
    'data-docx-part': 'item',
    role: 'option',
    '[attr.data-value]': 'item().value',
    '[attr.tabindex]': 'tabIndex()',
    '[attr.aria-selected]': 'widget.value() === item().value ? "true" : "false"',
    '[attr.disabled]': 'widget.isEnabled() ? null : ""',
    '(mousedown)': 'stop($event)',
    '(click)': 'widget.apply(item().value)',
  },
})
export class DocxContentControlWidgetItemDirective {
  /** The entry. */
  readonly item = input.required<ContentControlWidgetEntry>({
    alias: 'docxContentControlWidgetItem',
  });

  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  /** The selected entry takes the Tab key, or the first entry when none is selected. @internal */
  protected readonly tabIndex: Signal<number> = computed(() => {
    const items = this.widget.items();
    const value = this.widget.value();
    const item = this.item();
    const selected = items.some((entry) => entry.value === value);
    if (!selected) return items[0]?.value === item.value ? 0 : -1;
    return value === item.value ? 0 : -1;
  });

  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }
}

/** Wire an element as the action that steps the calendar back one month. @public */
@Directive({
  selector: '[docxContentControlWidgetPreviousMonth]',
  host: {
    'data-docx-part': 'previousMonth',
    '[attr.aria-label]': 'text()',
    '(mousedown)': 'stop($event)',
    '(click)': 'widget.previousMonth()',
  },
})
export class DocxContentControlWidgetPreviousMonthDirective {
  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  private readonly label = injectFormControlLabel();
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()('contentControl.calendar.previousMonth')
  );
  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }
}

/** Wire an element as the action that steps the calendar forward one month. @public */
@Directive({
  selector: '[docxContentControlWidgetNextMonth]',
  host: {
    'data-docx-part': 'nextMonth',
    '[attr.aria-label]': 'text()',
    '(mousedown)': 'stop($event)',
    '(click)': 'widget.nextMonth()',
  },
})
export class DocxContentControlWidgetNextMonthDirective {
  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  private readonly label = injectFormControlLabel();
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()('contentControl.calendar.nextMonth')
  );
  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }
}

/** Wire an element as the Today action: a press commits the current local date. @public */
@Directive({
  selector: '[docxContentControlWidgetToday]',
  host: {
    'data-docx-part': 'today',
    '[attr.disabled]': 'widget.isEnabled() ? null : ""',
    '(mousedown)': 'stop($event)',
    '(click)': 'widget.selectToday()',
  },
})
export class DocxContentControlWidgetTodayDirective {
  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }
}

/** Wire an element as the Apply action: a press commits the draft. @public */
@Directive({
  selector: '[docxContentControlWidgetApply]',
  host: {
    'data-docx-part': 'apply',
    '[attr.disabled]': 'widget.isEnabled() ? null : ""',
    '(click)': 'press()',
  },
})
export class DocxContentControlWidgetApplyDirective {
  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  /** @internal */
  protected press(): void {
    if (this.widget.kind() === 'date') this.widget.applyDateText();
    else this.widget.apply();
  }
}

/** Wire an element as the Cancel action: a press closes the popup without a write. @public */
@Directive({
  selector: '[docxContentControlWidgetCancel]',
  host: {
    'data-docx-part': 'cancel',
    '(click)': 'press($event)',
  },
})
export class DocxContentControlWidgetCancelDirective {
  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  /** @internal */
  protected press(event: Event): void {
    event.preventDefault();
    this.widget.cancel();
  }
}

/**
 * Wire a file input as the picture of a picture session. A chosen file replaces the control's
 * image through the session. Closing the file dialog without a file cancels the session.
 *
 * @public
 */
@Directive({
  selector: 'input[docxContentControlWidgetPicture]',
  host: {
    type: 'file',
    'data-docx-part': 'picture',
    '[attr.accept]': 'widget.accept',
    '[attr.aria-label]': 'text()',
    '[attr.aria-invalid]': 'widget.refused() || null',
    '(mousedown)': 'stop($event)',
    '(cancel)': 'widget.cancel()',
    '(change)': 'choose($event)',
  },
})
export class DocxContentControlWidgetPictureDirective {
  /** Open the browser's file dialog after the first render. Defaults to `true`. */
  readonly autoOpen = input(true, { transform: booleanAttribute });

  /** @internal */
  protected readonly widget: ContentControlWidgetState = injectWidget();
  private readonly label = injectFormControlLabel();
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()('contentControl.types.picture')
  );

  constructor() {
    const element = inject<ElementRef<HTMLInputElement>>(ElementRef).nativeElement;
    afterNextRender(
      () => {
        if (this.autoOpen()) element.click();
      },
      { injector: inject(Injector) }
    );
  }

  /** @internal */
  protected stop(event: Event): void {
    stopPress(event);
  }

  /** @internal */
  protected choose(event: Event): void {
    const target = event.target as HTMLInputElement;
    const file = target.files?.[0];
    target.value = '';
    if (file) void this.widget.replaceImage(file);
  }
}
