import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  Directive,
  ElementRef,
  Injector,
  TemplateRef,
  afterNextRender,
  booleanAttribute,
  computed,
  contentChildren,
  effect,
  inject,
  input,
  linkedSignal,
  untracked,
  viewChild,
  viewChildren,
  type Signal,
} from '@angular/core';
import {
  calendarDateText,
  calendarMonthNames,
  contentControlPopupKeyDown,
  contentControlPopupOpener,
  listenForOutsidePress,
  observeContentControlPopup,
  type CalendarDay,
  type ContentControlWidgetSession,
} from '@docx-editor.dev/core/editor';
import { DocxPartRegistry, DocxPartSlotDirective } from '../parts/part-slot';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import {
  DocxContentControlWidgetApplyDirective,
  DocxContentControlWidgetCancelDirective,
  DocxContentControlWidgetDayDirective,
  DocxContentControlWidgetItemDirective,
  DocxContentControlWidgetNextMonthDirective,
  DocxContentControlWidgetPartDirective,
  DocxContentControlWidgetPictureDirective,
  DocxContentControlWidgetPreviousMonthDirective,
  DocxContentControlWidgetTodayDirective,
} from './content-control-widget-parts';
import {
  DocxContentControlWidgetHost,
  createContentControlWidgetState,
  type ContentControlWidgetState,
} from './content-control-widget-state';

/**
 * Names one packaged part template, so `docx-editor-content-control-widget-part` finds it.
 *
 * @internal
 */
@Directive({ selector: 'ng-template[docxWidgetTemplate]' })
export class DocxWidgetTemplateDirective {
  readonly docxWidgetTemplate = input.required<string>();
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/** The controls whose focus the calendar grid keeps: month paging stays on its button. */
const NAVIGATION_PARTS =
  '[data-docx-part=previousMonth],[data-docx-part=nextMonth],[data-docx-part=month],[data-docx-part=year]';

/**
 * The packaged value popup of a drop-down list, combo box, date, building block gallery,
 * checkbox, or picture content control. Name it as the `contentControlWidget`,
 * `contentControlCheckbox`, or `contentControlPicture` entry of the popup registry, or render
 * it in your own entry with the `session` that your entry gets.
 *
 * It renders the arrangement that the engine paints on its own, from the same stylesheet
 * classes: a list, a list with free text entry, or a month calendar with a Today button. A
 * checkbox session applies its toggle at once and shows nothing. A picture session opens the
 * browser's file dialog, and keeps a retry input and a Cancel action.
 *
 * Restyle or replace a part with `docxContentControlWidgetPart` templates. Other content renders
 * after the parts. With `[preset]="false"`, only your content renders: compose it from
 * `<docx-editor-content-control-widget-part>`, the wiring directives, and
 * `injectContentControlWidget()`. A checkbox session then waits for your content to apply it.
 *
 * @example
 * ```ts
 * provideDocxEditorPopups({ contentControlWidget: DocxEditorContentControlWidgetComponent })
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-content-control-widget',
  imports: [
    NgTemplateOutlet,
    DocxPartSlotDirective,
    DocxWidgetTemplateDirective,
    DocxContentControlWidgetApplyDirective,
    DocxContentControlWidgetCancelDirective,
    DocxContentControlWidgetDayDirective,
    DocxContentControlWidgetItemDirective,
    DocxContentControlWidgetNextMonthDirective,
    DocxContentControlWidgetPictureDirective,
    DocxContentControlWidgetPreviousMonthDirective,
    DocxContentControlWidgetTodayDirective,
  ],
  providers: [
    DocxPartRegistry,
    {
      provide: DocxContentControlWidgetHost,
      useExisting: DocxEditorContentControlWidgetComponent,
    },
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <ng-template #projected><ng-content /></ng-template>
    <ng-template #plainText let-text>{{ text }}</ng-template>
    @if (!closed() && !immediate()) {
      <div
        #panel
        role="dialog"
        class="docx-content-control-widget-popup"
        [class]="className() ?? ''"
        [attr.aria-label]="typeLabel()"
        data-docx-popup="contentControlWidget"
        data-docx-part="popup"
        [attr.data-kind]="widget.kind()"
        (pointerdown)="$event.stopPropagation()"
        (keydown)="onKeydown($event)"
      >
        @if (preset()) {
          @switch (widget.kind()) {
            @case ('date') {
              <ng-container [ngTemplateOutlet]="calendarPart" />
            }
            @case ('picture') {
              <ng-container [ngTemplateOutlet]="picturePart" />
              <ng-container [ngTemplateOutlet]="errorPart" />
              <ng-container [ngTemplateOutlet]="cancelPart" />
            }
            @case ('comboBox') {
              <ng-container [ngTemplateOutlet]="inputPart" />
              <ng-container [ngTemplateOutlet]="listPart" />
              <ng-container [ngTemplateOutlet]="errorPart" />
              <ng-container [ngTemplateOutlet]="footerPart" />
            }
            @default {
              <ng-container [ngTemplateOutlet]="listPart" />
              <ng-container [ngTemplateOutlet]="errorPart" />
            }
          }
        }
        <ng-container [ngTemplateOutlet]="projected" />
      </div>
    }

    <ng-template #calendarPart docxWidgetTemplate="calendar">
      <div
        *docxPartSlot="'calendar'; let content"
        class="docx-content-control-calendar"
        data-docx-part="calendar"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container [ngTemplateOutlet]="headerPart" />
          <ng-container [ngTemplateOutlet]="weekdaysPart" />
          <ng-container [ngTemplateOutlet]="gridPart" />
          <div class="docx-content-control-calendar-entry" data-docx-part="dateEntry">
            <ng-container [ngTemplateOutlet]="todayPart" />
            <ng-container [ngTemplateOutlet]="inputPart" />
          </div>
          <ng-container [ngTemplateOutlet]="errorPart" />
          <ng-container [ngTemplateOutlet]="footerPart" />
        }
      </div>
    </ng-template>

    <ng-template #headerPart docxWidgetTemplate="header">
      <div
        *docxPartSlot="'header'; let content"
        class="docx-content-control-calendar-header"
        data-docx-part="header"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container [ngTemplateOutlet]="previousMonthPart" />
          <ng-container [ngTemplateOutlet]="navigationPart" />
          <ng-container [ngTemplateOutlet]="nextMonthPart" />
          <ng-container [ngTemplateOutlet]="titlePart" [ngTemplateOutletContext]="announced" />
        }
      </div>
    </ng-template>

    <ng-template #previousMonthPart docxWidgetTemplate="previousMonth">
      <button
        *docxPartSlot="'previousMonth'; let content"
        type="button"
        class="docx-content-control-calendar-nav"
        docxContentControlWidgetPreviousMonth
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: '‹' }"
        />
      </button>
    </ng-template>

    <ng-template #nextMonthPart docxWidgetTemplate="nextMonth">
      <button
        *docxPartSlot="'nextMonth'; let content"
        type="button"
        class="docx-content-control-calendar-nav"
        docxContentControlWidgetNextMonth
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: '›' }"
        />
      </button>
    </ng-template>

    <ng-template #titlePart docxWidgetTemplate="title" let-announce>
      <div
        *docxPartSlot="'title'; let content"
        class="docx-content-control-calendar-title"
        [class.docx-content-control-calendar-announcement]="!!announce"
        data-docx-part="title"
        aria-live="polite"
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: widget.calendar().title }"
        />
      </div>
    </ng-template>

    <ng-template #navigationPart docxWidgetTemplate="navigation">
      <div
        *docxPartSlot="'navigation'; let content"
        class="docx-content-control-calendar-navigation"
        data-docx-part="navigation"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container [ngTemplateOutlet]="monthPart" />
          <ng-container [ngTemplateOutlet]="yearPart" />
        }
      </div>
    </ng-template>

    <ng-template #monthPart docxWidgetTemplate="month">
      <select
        *docxPartSlot="'month'"
        class="docx-content-control-calendar-month"
        data-docx-part="month"
        [attr.aria-label]="label()('contentControl.calendar.month')"
        (change)="pickMonth($event)"
      >
        @for (name of monthNames(); track $index) {
          <option [value]="$index" [selected]="$index === widget.calendar().month">
            {{ name }}
          </option>
        }
      </select>
    </ng-template>

    <ng-template #yearPart docxWidgetTemplate="year">
      <input
        *docxPartSlot="'year'"
        type="number"
        min="100"
        max="9999"
        class="docx-content-control-calendar-year"
        data-docx-part="year"
        [attr.aria-label]="label()('contentControl.calendar.year')"
        [value]="widget.calendar().year"
        (keydown)="onYearKeydown($event)"
        (change)="pickYear($event)"
      />
    </ng-template>

    <ng-template #weekdaysPart docxWidgetTemplate="weekdays">
      <div
        *docxPartSlot="'weekdays'; let content"
        class="docx-content-control-calendar-weekdays"
        data-docx-part="weekdays"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          @for (name of widget.calendar().weekdays; track $index) {
            <span>{{ name }}</span>
          }
        }
      </div>
    </ng-template>

    <ng-template #gridPart docxWidgetTemplate="grid">
      <div
        *docxPartSlot="'grid'; let content"
        class="docx-content-control-calendar-grid"
        data-docx-part="grid"
        role="grid"
        [attr.aria-label]="widget.calendar().title"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          @for (week of weeks(); track $index) {
            <div role="row" class="docx-content-control-calendar-week">
              @for (day of week; track day.iso) {
                <button
                  type="button"
                  class="docx-content-control-calendar-day"
                  [docxContentControlWidgetDay]="day"
                >
                  {{ day.day }}
                </button>
              }
            </div>
          }
        }
      </div>
    </ng-template>

    <ng-template #todayPart docxWidgetTemplate="today">
      <button
        *docxPartSlot="'today'; let content"
        type="button"
        class="docx-content-control-calendar-today"
        docxContentControlWidgetToday
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: label()('contentControl.calendar.today') }"
        />
      </button>
    </ng-template>

    <ng-template #listPart docxWidgetTemplate="list">
      <div
        *docxPartSlot="'list'; let content"
        class="docx-content-control-menu-list"
        data-docx-part="list"
        role="listbox"
        [id]="widget.listId"
        [attr.aria-label]="typeLabel()"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else if (widget.kind() === 'buildingBlockGallery' && widget.items().length === 0) {
          <div
            class="docx-content-control-menu-empty"
            data-docx-part="empty"
            role="note"
            tabindex="0"
          >
            {{ label()('contentControl.gallery.empty') }}
          </div>
        } @else {
          @for (item of widget.items(); track $index) {
            <button
              type="button"
              class="docx-content-control-menu-item"
              [docxContentControlWidgetItem]="item"
            >
              {{ item.displayText }}
            </button>
          }
        }
      </div>
    </ng-template>

    <ng-template #inputPart docxWidgetTemplate="input">
      <input
        *docxPartSlot="'input'"
        type="text"
        class="docx-content-control-menu-input"
        data-docx-part="input"
        [attr.aria-label]="typeLabel()"
        [value]="widget.kind() === 'date' ? widget.dateText() : widget.value()"
        [attr.placeholder]="placeholder()"
        [attr.aria-invalid]="widget.refused() || null"
        [attr.role]="combo() ? 'combobox' : null"
        [attr.aria-expanded]="combo() ? 'true' : null"
        [attr.aria-controls]="combo() ? widget.listId : null"
        [attr.aria-autocomplete]="combo() ? 'list' : null"
        (keydown)="onInputKeydown($event)"
        (mousedown)="$event.stopPropagation()"
        (input)="onInput($event)"
      />
    </ng-template>

    <ng-template #picturePart docxWidgetTemplate="picture">
      <input
        *docxPartSlot="'picture'"
        class="docx-content-control-picture-input"
        docxContentControlWidgetPicture
        [autoOpen]="autoOpenPicture()"
      />
    </ng-template>

    <ng-template #errorPart docxWidgetTemplate="error">
      @if (widget.refused()) {
        <div
          *docxPartSlot="'error'; let content"
          class="docx-content-control-widget-error"
          data-docx-part="error"
          role="alert"
        >
          <ng-container
            [ngTemplateOutlet]="content ?? plainText"
            [ngTemplateOutletContext]="{ $implicit: label()('disabledReason.invalidValue') }"
          />
        </div>
      }
    </ng-template>

    <ng-template #footerPart docxWidgetTemplate="footer">
      <div
        *docxPartSlot="'footer'; let content"
        class="docx-dialog__footer"
        data-docx-part="footer"
      >
        @if (content) {
          <ng-container [ngTemplateOutlet]="content" />
        } @else {
          <ng-container [ngTemplateOutlet]="cancelPart" />
          <ng-container [ngTemplateOutlet]="applyPart" />
        }
      </div>
    </ng-template>

    <ng-template #applyPart docxWidgetTemplate="apply">
      <button
        *docxPartSlot="'apply'; let content"
        type="button"
        class="docx-dialog__button docx-dialog__button--primary"
        docxContentControlWidgetApply
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: label()('common.apply') }"
        />
      </button>
    </ng-template>

    <ng-template #cancelPart docxWidgetTemplate="cancel">
      <button
        *docxPartSlot="'cancel'; let content"
        type="button"
        class="docx-dialog__button"
        docxContentControlWidgetCancel
      >
        <ng-container
          [ngTemplateOutlet]="content ?? plainText"
          [ngTemplateOutletContext]="{ $implicit: label()('common.cancel') }"
        />
      </button>
    </ng-template>
  `,
})
export class DocxEditorContentControlWidgetComponent {
  /** The session that the engine opened for the control. */
  readonly session = input.required<ContentControlWidgetSession>();
  /** Classes to add to the popup element. */
  readonly className = input<string | undefined>(undefined);
  /**
   * Render the packaged arrangement. `false` renders only your content, and a checkbox session
   * waits for your content to apply it.
   */
  readonly preset = input(true, { transform: booleanAttribute });
  /** Open the browser's file dialog when a picture session opens. Defaults to `true`. */
  readonly autoOpenPicture = input(true, { transform: booleanAttribute });

  /** The draft state, which `injectContentControlWidget()` also returns. */
  readonly widget: ContentControlWidgetState = createContentControlWidgetState(this.session);

  /** @internal */
  protected readonly label: Signal<DocxEditorTranslate> = injectFormControlLabel();
  /** @internal */
  protected readonly announced = { $implicit: true };
  /** True after the session ended. @internal */
  protected readonly closed = linkedSignal(() => this.session().signal.aborted);
  /** A checkbox session without host content toggles at once and shows nothing. @internal */
  protected readonly immediate: Signal<boolean> = computed(
    () => this.preset() && this.widget.kind() === 'checkbox'
  );
  /** @internal */
  protected readonly typeLabel: Signal<string> = computed(() =>
    this.label()(`contentControl.types.${this.widget.kind()}`)
  );
  /** @internal */
  protected readonly combo: Signal<boolean> = computed(() => this.widget.kind() === 'comboBox');
  /** @internal */
  protected readonly placeholder: Signal<string | null> = computed(() =>
    this.widget.kind() === 'date'
      ? calendarDateText('2006-11-22', this.widget.session().locale)
      : null
  );
  /** @internal */
  protected readonly monthNames: Signal<readonly string[]> = computed(() =>
    calendarMonthNames(this.widget.session().locale)
  );
  /** The six weeks of the month in view. @internal */
  protected readonly weeks: Signal<readonly (readonly CalendarDay[])[]> = computed(() => {
    const days = this.widget.calendar().days;
    return Array.from({ length: 6 }, (_, index) => days.slice(index * 7, index * 7 + 7));
  });

  private readonly panel = viewChild<ElementRef<HTMLElement>>('panel');
  private readonly parts = contentChildren(DocxContentControlWidgetPartDirective);
  private readonly templates = viewChildren(DocxWidgetTemplateDirective);
  private readonly injector = inject(Injector);
  private opener: HTMLElement | null = null;
  private focusPanel: HTMLElement | null = null;
  private readonly toggled = new WeakSet<ContentControlWidgetSession>();

  constructor() {
    inject(DocxPartRegistry, { self: true }).connectParts(this.parts, (part) =>
      part.docxContentControlWidgetPart()
    );
    effect((onCleanup) => {
      const session = this.session();
      untracked(() => {
        if (this.focusPanel) this.restoreFocus();
        this.opener = contentControlPopupOpener(session.anchor);
      });
      const abort = () => {
        this.restoreFocus();
        this.closed.set(true);
      };
      session.signal.addEventListener('abort', abort, { once: true });
      onCleanup(() => session.signal.removeEventListener('abort', abort));
    });
    effect(() => {
      const session = this.session();
      if (!this.immediate() || session.signal.aborted || this.toggled.has(session)) return;
      this.toggled.add(session);
      untracked(() => session.apply(session.value === 'true' ? 'false' : 'true'));
    });
    effect((onCleanup) => {
      const element = this.panel()?.nativeElement;
      const session = this.session();
      if (!element) return;
      this.focusPanel = element;
      if (session.anchor) onCleanup(observeContentControlPopup(element, session.anchor));
      afterNextRender(() => this.focusFirst(element), { injector: this.injector });
    });
    effect(() => {
      this.widget.focusIso();
      this.widget.calendar();
      const element = this.panel()?.nativeElement;
      if (!element) return;
      afterNextRender(() => this.focusGridDay(element), { injector: this.injector });
    });
    effect((onCleanup) => {
      const element = this.panel()?.nativeElement;
      if (!element || this.closed()) return;
      onCleanup(
        listenForOutsidePress({ popup: element, close: () => untracked(this.session).cancel() })
      );
    });
    inject(DestroyRef).onDestroy(() => this.restoreFocus());
  }

  /** The packaged template of the part `name`. @internal */
  partTemplate(name: string): TemplateRef<unknown> | null {
    return this.templates().find((entry) => entry.docxWidgetTemplate() === name)?.template ?? null;
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const panel = event.currentTarget as HTMLElement;
    contentControlPopupKeyDown(panel, event, () => this.session().cancel());
    this.widget.listNavigation.keyDown(event, panel);
  }

  /** @internal */
  protected onInput(event: Event): void {
    const text = (event.target as HTMLInputElement).value;
    if (this.widget.kind() === 'date') this.widget.setDateText(text);
    else this.widget.setValue(text);
  }

  /** @internal */
  protected onInputKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    if (this.widget.kind() === 'date') this.widget.applyDateText();
    else this.widget.apply();
  }

  /** @internal */
  protected pickMonth(event: Event): void {
    const month = Number((event.target as HTMLSelectElement).value);
    this.widget.showMonth(this.widget.calendar().year, month);
  }

  /** @internal */
  protected onYearKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    (event.currentTarget as HTMLInputElement).blur();
  }

  /** A refused year snaps back to the month in view, as the engine's own menu does. @internal */
  protected pickYear(event: Event): void {
    const field = event.target as HTMLInputElement;
    const year = Number(field.value);
    const calendar = this.widget.calendar();
    if (!Number.isInteger(year) || year < 100 || year > 9999) {
      field.value = String(calendar.year);
      return;
    }
    this.widget.showMonth(year, calendar.month);
  }

  /** The calendar grid places its own focus; other popups focus their first control. */
  private focusFirst(element: HTMLElement): void {
    if (!element.isConnected || element.querySelector('[data-docx-part="grid"]')) return;
    (
      element.querySelector<HTMLElement>('input') ??
      element.querySelector<HTMLElement>('[role=option][tabindex="0"]') ??
      element.querySelector<HTMLElement>('select,button,[data-docx-part=empty]')
    )?.focus({ preventScroll: true });
  }

  /**
   * Roving focus: after the grid renders, perhaps a new month, focus the day that the reader
   * moved to, else the selected day, else today, else the first day of the month.
   */
  private focusGridDay(element: HTMLElement): void {
    const grid = element.querySelector<HTMLElement>('[data-docx-part="grid"]');
    if (!grid) return;
    if (grid.ownerDocument.activeElement?.closest(NAVIGATION_PARTS)) return;
    const focusIso = untracked(this.widget.focusIso);
    const target =
      (focusIso ? grid.querySelector<HTMLElement>(`[data-iso="${focusIso}"]`) : null) ??
      grid.querySelector<HTMLElement>('[data-selected]') ??
      grid.querySelector<HTMLElement>('[data-today]:not([data-other-month])') ??
      grid.querySelector<HTMLElement>('[data-docx-part="day"]:not([data-other-month])');
    target?.focus({ preventScroll: true });
  }

  /** Give the focus back to the opener when it is still inside the popup or nowhere. */
  private restoreFocus(): void {
    const previous = this.opener;
    const element = this.focusPanel;
    this.opener = null;
    this.focusPanel = null;
    if (!previous?.isConnected || !element) return;
    const active = element.ownerDocument.activeElement;
    if (active === element.ownerDocument.body || (active && element.contains(active))) {
      previous.focus({ preventScroll: true });
    }
  }
}
