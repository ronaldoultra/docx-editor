import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  ViewEncapsulation,
  computed,
  effect,
  inject,
  input,
  output,
  signal,
  untracked,
  viewChild,
  type InputSignal,
  type OutputEmitterRef,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import type { PageSetup } from '@docx-editor.dev/core/contracts/editor';
import {
  SNAP_TWIPS_CM,
  SNAP_TWIPS_INCH,
  dragIndent,
  handlePosition,
  hostDocumentOf,
  type RulerIndent,
  type RulerIndentHandle,
  type RulerPageMetrics,
} from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import {
  HORIZONTAL_RULER_HEIGHT,
  dragTooltipStyle,
  formatRulerValue,
  handleView,
  horizontalTabs,
  horizontalTicks,
  marginZoneStyle,
  type HorizontalRulerHandleView,
  type HorizontalRulerTabView,
  type HorizontalRulerTickView,
  type RulerStyle,
  type RulerTabStop,
} from './horizontal-ruler-view';
import { MIN_CONTENT_TWIPS, formatPx, pixelsToTwips, twipsToPixels } from './ruler-units';

const DEFAULT_PAGE_WIDTH_TWIPS = 12240;
const DEFAULT_MARGIN_TWIPS = 1440;
const FLUSH: RulerIndent = { left: 0, right: 0, firstLine: 0 };
const HANDLE_LABELS = {
  firstLine: 'ruler.firstLineIndent',
  hanging: 'ruler.hangingIndent',
  left: 'ruler.leftIndent',
  right: 'ruler.rightIndent',
} as const;

/** A part of the horizontal ruler that a drag moves. @internal */
export type HorizontalRulerMarker = 'leftMargin' | 'rightMargin' | RulerIndentHandle;

/** The value that a drag shows in its tooltip. @internal */
export interface HorizontalRulerDragTip {
  readonly text: string;
  readonly style: RulerStyle;
}

/**
 * The horizontal ruler of one page, from its inputs alone. It paints ticks along the page width,
 * the grey margin zones, the tab stops, and Word's four indent handles: the first line, the
 * hanging indent, the left box, and the right indent. A drag in a margin zone moves the margin.
 * A drag of a handle moves the indents, and the arrow keys move a handle one grid step (`Shift`:
 * one twip). `Alt` during a drag turns off the snap grid.
 *
 * The ruler changes nothing itself. A margin drag emits `leftMarginChange` or
 * `rightMarginChange` while it moves and `marginDragEnd` when it ends. An indent drag emits
 * `indentChange` and then `indentDragEnd`. A double click on a tab stop emits `tabMarkRemove`.
 * Inside an editor root, use `<docx-editor-horizontal-ruler>`, which applies the changes.
 *
 * @example
 * ```html
 * <docx-horizontal-ruler
 *   [pageSetup]="pageSetup()"
 *   [editable]="true"
 *   (leftMarginChange)="left.set($event)"
 *   (marginDragEnd)="save()"
 * />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-horizontal-ruler',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    <div
      #ruler
      role="group"
      [class]="rulerClass()"
      [style]="rulerStyle()"
      [attr.aria-label]="t()('ruler.horizontal')"
    >
      <div
        class="docx-ruler-margin docx-ruler-margin-left"
        [style]="leftZone()"
        (pointerdown)="startMarginDrag($event, 'leftMargin')"
      ></div>
      <div
        class="docx-ruler-margin docx-ruler-margin-right"
        [style]="rightZone()"
        (pointerdown)="startMarginDrag($event, 'rightMargin')"
      ></div>
      <div [style]="tickLayer">
        @for (tick of ticks(); track $index) {
          <div [style]="tick.line"></div>
          @if (tick.label) {
            <div [style]="tick.labelStyle">{{ tick.label }}</div>
          }
        }
      </div>
      @for (tab of tabs(); track tab.position) {
        <div
          class="docx-ruler-tab"
          [style]="tab.style"
          [attr.title]="tab.title"
          (dblclick)="removeTab($event, tab.position)"
        >
          {{ tab.symbol }}
        </div>
      }
      @for (handle of handles(); track handle.handle) {
        <div
          role="slider"
          aria-orientation="horizontal"
          [class]="handle.className"
          [style]="handle.style"
          [attr.aria-label]="handle.label"
          [attr.aria-valuenow]="handle.value"
          [attr.aria-valuemin]="handle.minimum"
          [attr.aria-valuemax]="handle.maximum"
          [attr.aria-valuetext]="handle.valueText"
          [attr.aria-disabled]="indentDraggable() ? null : 'true'"
          [attr.tabindex]="indentDraggable() ? 0 : -1"
          (pointerenter)="hovered.set(handle.handle)"
          (pointerleave)="hovered.set(null)"
          (pointerdown)="startIndentDrag($event, handle.handle)"
          (keydown)="onKey($event, handle.handle)"
        >
          <div [style]="handle.shape"></div>
        </div>
      }
      @if (tip(); as tip) {
        <div [style]="tip.style">{{ tip.text }}</div>
      }
    </div>
  `,
})
export class DocxHorizontalRulerComponent {
  /** The page size and margins. Without it, the ruler shows a Letter page with 1 inch margins. */
  readonly pageSetup: InputSignal<PageSetup | null | undefined> = input<
    PageSetup | null | undefined
  >(undefined);
  /** The zoom factor of the pages. Defaults to `1`. */
  readonly zoom: InputSignal<number | undefined> = input<number | undefined>(undefined);
  /** True when the margin zones move. Defaults to `false`. */
  readonly editable: InputSignal<boolean> = input<boolean>(false);
  /**
   * Paint the four indent handles. Defaults to `false`, so a ruler without a paragraph does not
   * show handles at zero. The handles show also when `indentEditable` is `false`, as in Word.
   */
  readonly showIndentHandles: InputSignal<boolean> = input<boolean>(false);
  /** The paragraph indents in twips. `firstLine` is negative for a hanging indent. */
  readonly indent: InputSignal<RulerIndent | null | undefined> = input<
    RulerIndent | null | undefined
  >(undefined);
  /** True when the indent handles move. Defaults to `false`. */
  readonly indentEditable: InputSignal<boolean> = input<boolean>(false);
  /** The unit of the ticks and the snap grid. Defaults to `'inch'`. */
  readonly unit: InputSignal<'inch' | 'cm' | undefined> = input<'inch' | 'cm' | undefined>(
    undefined
  );
  /** Extra classes for the ruler. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the ruler. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);
  /** The tab stops of the paragraph. */
  readonly tabMarks: InputSignal<readonly RulerTabStop[] | null | undefined> = input<
    readonly RulerTabStop[] | null | undefined
  >(undefined);

  /** The new left margin, in twips, while a drag moves it. */
  readonly leftMarginChange: OutputEmitterRef<number> = output<number>();
  /** The new right margin, in twips, while a drag moves it. */
  readonly rightMarginChange: OutputEmitterRef<number> = output<number>();
  /** A margin drag ended: the moment to apply the margins. */
  readonly marginDragEnd: OutputEmitterRef<void> = output<void>();
  /** The new indents while a drag or a key moves a handle. */
  readonly indentChange: OutputEmitterRef<RulerIndent> = output<RulerIndent>();
  /** An indent drag ended, or a key moved a handle: the moment to apply the indents. */
  readonly indentDragEnd: OutputEmitterRef<void> = output<void>();
  /** The position, in twips, of the tab stop that a double click removes. */
  readonly tabMarkRemove: OutputEmitterRef<number> = output<number>();

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly hovered: WritableSignal<HorizontalRulerMarker | null> =
    signal<HorizontalRulerMarker | null>(null);
  /** @internal */
  protected readonly tickLayer: RulerStyle = {
    position: 'absolute',
    top: '0',
    left: '0',
    right: '0',
    height: '20px',
    'pointer-events': 'none',
  };
  private readonly dragging = signal<HorizontalRulerMarker | null>(null);
  private readonly dragValue = signal<{ twips: number; px: number } | null>(null);
  private readonly ruler = viewChild.required<ElementRef<HTMLElement>>('ruler');

  private readonly geometry = computed(() => {
    const setup = this.pageSetup() ?? null;
    const pageWidth = setup?.pageWidthTwips ?? DEFAULT_PAGE_WIDTH_TWIPS;
    const leftMargin = setup?.marginsTwips.left ?? DEFAULT_MARGIN_TWIPS;
    const rightMargin = setup?.marginsTwips.right ?? DEFAULT_MARGIN_TWIPS;
    const page: RulerPageMetrics = { pageWidth, leftMargin, rightMargin };
    return {
      page,
      gutter: setup?.gutterTwips ?? 0,
      current: this.indent() ?? FLUSH,
      zoom: this.zoom() ?? 1,
      unit: this.unit() ?? 'inch',
    };
  });

  /** True when the indent handles show and move. @internal */
  protected readonly indentDraggable: Signal<boolean> = computed(
    () => this.showIndentHandles() && this.indentEditable()
  );

  /** @internal */
  protected readonly rulerClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-horizontal-ruler${extra ? ` ${extra}` : ''}`;
  });

  /** @internal */
  protected readonly rulerStyle: Signal<RulerStyle> = computed(() => {
    const { page, zoom } = this.geometry();
    return {
      position: 'relative',
      width: formatPx(twipsToPixels(page.pageWidth) * zoom),
      height: formatPx(HORIZONTAL_RULER_HEIGHT),
      'background-color': 'transparent',
      overflow: 'visible',
      'user-select': 'none',
      'touch-action': 'none',
      cursor: this.dragging() ? 'ew-resize' : 'default',
      'flex-shrink': '0',
      'margin-inline': 'auto',
      ...this.styles(),
    };
  });

  /** @internal */
  protected readonly leftZone: Signal<RulerStyle> = computed(() => {
    const { page, zoom } = this.geometry();
    return marginZoneStyle('left', twipsToPixels(page.leftMargin) * zoom, this.editable());
  });

  /** @internal */
  protected readonly rightZone: Signal<RulerStyle> = computed(() => {
    const { page, zoom } = this.geometry();
    return marginZoneStyle('right', twipsToPixels(page.rightMargin) * zoom, this.editable());
  });

  /** @internal */
  protected readonly ticks: Signal<HorizontalRulerTickView[]> = computed(() => {
    const { page, current, unit, zoom } = this.geometry();
    return horizontalTicks(page, current, unit, zoom);
  });

  /** @internal */
  protected readonly tabs: Signal<HorizontalRulerTabView[]> = computed(() => {
    const { page, current, zoom } = this.geometry();
    return horizontalTabs(this.tabMarks() ?? [], page, current, zoom);
  });

  /** @internal */
  protected readonly handles: Signal<HorizontalRulerHandleView[]> = computed(() => {
    if (!this.showIndentHandles()) return [];
    const { page, current, zoom, unit } = this.geometry();
    const t = this.t();
    const editable = this.indentDraggable();
    const dragging = this.dragging();
    const hovered = this.hovered();
    const values: Record<RulerIndentHandle, number> = {
      firstLine: current.firstLine,
      hanging: current.left,
      left: current.left,
      right: current.right,
    };
    return (['firstLine', 'hanging', 'left', 'right'] as const).map((handle) =>
      handleView({
        handle,
        positionPx: twipsToPixels(handlePosition(handle, current, page)) * zoom,
        editable,
        dragging: dragging === handle,
        hovered: hovered === handle,
        label: t(HANDLE_LABELS[handle]),
        value: values[handle],
        pageWidthTwips: page.pageWidth,
        unit,
      })
    );
  });

  /** @internal */
  protected readonly tip: Signal<HorizontalRulerDragTip | null> = computed(() => {
    const value = this.dragValue();
    if (!this.dragging() || !value) return null;
    return {
      text: formatRulerValue(value.twips, this.geometry().unit),
      style: dragTooltipStyle(value.px),
    };
  });

  constructor() {
    const zone = inject(NgZone);
    effect((onCleanup) => {
      const marker = this.dragging();
      if (!marker) return;
      const element = untracked(this.ruler).nativeElement;
      const doc = hostDocumentOf(element);
      const move = (event: PointerEvent) => this.move(marker, event, element);
      const end = () => this.endDrag(marker);
      zone.runOutsideAngular(() => {
        doc.addEventListener('pointermove', move);
        doc.addEventListener('pointerup', end);
        doc.addEventListener('pointercancel', end);
      });
      onCleanup(() => {
        doc.removeEventListener('pointermove', move);
        doc.removeEventListener('pointerup', end);
        doc.removeEventListener('pointercancel', end);
      });
    });
  }

  /** @internal */
  protected startMarginDrag(event: PointerEvent, marker: 'leftMargin' | 'rightMargin'): void {
    if (!this.editable()) return;
    event.preventDefault();
    this.dragging.set(marker);
  }

  /** @internal */
  protected startIndentDrag(event: PointerEvent, handle: RulerIndentHandle): void {
    if (!this.indentDraggable()) return;
    event.preventDefault();
    event.stopPropagation();
    this.dragging.set(handle);
  }

  /** @internal */
  protected onKey(event: KeyboardEvent, handle: RulerIndentHandle): void {
    if (!this.indentDraggable()) return;
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    event.preventDefault();
    const { page, current, unit } = this.geometry();
    const step = event.shiftKey ? 1 : Math.round(unit === 'cm' ? SNAP_TWIPS_CM : SNAP_TWIPS_INCH);
    const at = handlePosition(handle, current, page);
    const direction = event.key === 'ArrowLeft' ? -1 : 1;
    this.indentChange.emit(
      dragIndent(handle, at + direction * step, current, page, { unit, precise: true })
    );
    this.indentDragEnd.emit();
  }

  /** @internal */
  protected removeTab(event: MouseEvent, position: number): void {
    event.stopPropagation();
    this.tabMarkRemove.emit(position);
  }

  private move(marker: HorizontalRulerMarker, event: PointerEvent, element: HTMLElement): void {
    const { page, gutter, current, zoom, unit } = untracked(this.geometry);
    const position = pixelsToTwips((event.clientX - element.getBoundingClientRect().left) / zoom);
    const px = twipsToPixels(position) * zoom;
    if (marker === 'leftMargin') {
      const maximum = page.pageWidth - page.rightMargin - gutter - MIN_CONTENT_TWIPS;
      const twips = Math.round(Math.max(0, Math.min(position, maximum)));
      this.dragValue.set({ twips, px });
      this.leftMarginChange.emit(twips);
      return;
    }
    if (marker === 'rightMargin') {
      const maximum = page.pageWidth - page.leftMargin - gutter - MIN_CONTENT_TWIPS;
      const twips = Math.round(Math.max(0, Math.min(page.pageWidth - position, maximum)));
      this.dragValue.set({ twips, px });
      this.rightMarginChange.emit(twips);
      return;
    }
    const next = dragIndent(marker, position, current, page, { unit, precise: event.altKey });
    const twips =
      marker === 'right' ? next.right : marker === 'firstLine' ? next.firstLine : next.left;
    this.dragValue.set({ twips, px });
    this.indentChange.emit(next);
  }

  private endDrag(marker: HorizontalRulerMarker): void {
    this.dragging.set(null);
    this.dragValue.set(null);
    if (marker === 'leftMargin' || marker === 'rightMargin') this.marginDragEnd.emit();
    else this.indentDragEnd.emit();
  }
}
