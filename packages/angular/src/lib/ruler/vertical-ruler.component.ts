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
} from '@angular/core';
import type { PageSetup } from '@docx-editor.dev/core/contracts/editor';
import { hostDocumentOf } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectChromeDir, injectTranslation, type DocxEditorDirection } from '../i18n';
import {
  MIN_CONTENT_TWIPS,
  TWIPS_PER_CM,
  TWIPS_PER_INCH,
  formatPx,
  pixelsToTwips,
  twipsToPixels,
} from './ruler-units';

/**
 * The width, in px, of the vertical ruler.
 *
 * @public
 */
export const RULER_WIDTH = 20;

const DEFAULT_PAGE_HEIGHT_TWIPS = 15840;
const DEFAULT_MARGIN_TWIPS = 1440;
const TICK_COLOR = 'var(--doc-text-subtle)';
const TEXT_COLOR = 'var(--doc-text-muted)';
const MARKER_COLOR = 'var(--doc-primary)';
const MARKER_ACTIVE_COLOR = 'var(--doc-primary-hover)';
const KEYS = ['ArrowUp', 'ArrowDown', 'Home', 'End'];

/** A margin marker of the vertical ruler. @internal */
export type RulerMarker = 'topMargin' | 'bottomMargin';

/** One tick of the vertical ruler, ready to paint. @internal */
export interface VerticalRulerTickView {
  readonly line: Readonly<Record<string, string>>;
  readonly label: string | null;
  readonly labelStyle: Readonly<Record<string, string>>;
}

/** One margin marker of the vertical ruler, ready to paint. @internal */
export interface VerticalRulerMarkerView {
  readonly type: RulerMarker;
  readonly className: string;
  readonly style: Readonly<Record<string, string>>;
  readonly triangle: Readonly<Record<string, string>>;
  readonly label: string;
  readonly value: number;
  readonly maximum: number;
  readonly valueText: string;
}

/** Tick offsets in px and lengths for one page height, every 1/8 inch or every millimeter. */
function verticalTicks(
  pageHeightTwips: number,
  zoom: number,
  unit: 'inch' | 'cm'
): { position: number; width: number; label: string | null }[] {
  const inch = unit === 'inch';
  const stepTwips = inch ? TWIPS_PER_INCH / 8 : TWIPS_PER_CM / 10;
  const perUnit = inch ? 8 : 10;
  const ticks: { position: number; width: number; label: string | null }[] = [];
  const count = Math.ceil(pageHeightTwips / stepTwips);
  for (let i = 0; i <= count; i++) {
    const twips = i * stepTwips;
    if (twips > pageHeightTwips) break;
    const position = twipsToPixels(twips) * zoom;
    if (i % perUnit === 0) {
      const whole = i / perUnit;
      ticks.push({ position, width: 10, label: whole > 0 ? String(whole) : null });
    } else if (i % (perUnit / 2) === 0) {
      ticks.push({ position, width: 6, label: null });
    } else if (inch && i % 2 === 0) {
      ticks.push({ position, width: 4, label: null });
    } else {
      ticks.push({ position, width: inch ? 2 : 3, label: null });
    }
  }
  return ticks;
}

/**
 * The vertical ruler of one page, from its inputs alone. It paints ticks along the page height
 * and two margin markers. The markers move with a mouse drag, and with the arrow keys, `Home`,
 * and `End`. `Shift` with an arrow key moves one twip.
 *
 * The ruler changes nothing itself. A drag emits `topMarginChange` or `bottomMarginChange` while
 * it moves and `marginDragEnd` when it ends. A key emits a change and then `marginDragEnd`.
 * Inside an editor root, use `<docx-editor-vertical-ruler>`, which applies the margins.
 *
 * @example
 * ```html
 * <docx-vertical-ruler
 *   [pageSetup]="pageSetup()"
 *   [editable]="true"
 *   (topMarginChange)="top.set($event)"
 *   (marginDragEnd)="save()"
 * />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-vertical-ruler',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    <div
      #ruler
      role="group"
      [class]="rulerClass()"
      [style]="rulerStyle()"
      [attr.dir]="dir() ?? null"
      [attr.aria-label]="t()('ruler.vertical')"
    >
      <div style="position: absolute; top: 0; bottom: 0; inset-inline: 0; pointer-events: none">
        @for (tick of ticks(); track $index) {
          <div [style]="tick.line"></div>
          @if (tick.label) {
            <div [style]="tick.labelStyle">{{ tick.label }}</div>
          }
        }
      </div>
      @for (marker of markers(); track marker.type) {
        <div
          role="slider"
          aria-orientation="vertical"
          aria-valuemin="0"
          [class]="marker.className"
          [style]="marker.style"
          [attr.aria-label]="marker.label"
          [attr.aria-valuenow]="marker.value"
          [attr.aria-valuemax]="marker.maximum"
          [attr.aria-valuetext]="marker.valueText"
          [attr.aria-disabled]="editable() ? 'false' : 'true'"
          [attr.tabindex]="editable() ? 0 : -1"
          (mousedown)="startDrag($event, marker.type)"
          (keydown)="onKey($event, marker.type)"
        >
          <div [style]="marker.triangle"></div>
        </div>
      }
    </div>
  `,
})
export class DocxVerticalRulerComponent {
  /** The page size and margins. Without it, the ruler shows a Letter page with 1 inch margins. */
  readonly pageSetup: InputSignal<PageSetup | null | undefined> = input<
    PageSetup | null | undefined
  >(undefined);
  /** The zoom factor of the pages. Defaults to `1`. */
  readonly zoom: InputSignal<number | undefined> = input<number | undefined>(undefined);
  /** True when the margin markers move. Defaults to `false`. */
  readonly editable: InputSignal<boolean> = input<boolean>(false);
  /** The unit of the ticks and the key step. Defaults to `'inch'`. */
  readonly unit: InputSignal<'inch' | 'cm' | undefined> = input<'inch' | 'cm' | undefined>(
    undefined
  );
  /** Extra classes for the ruler. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the ruler. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);

  /** The new top margin, in twips, while a drag or a key moves it. */
  readonly topMarginChange: OutputEmitterRef<number> = output<number>();
  /** The new bottom margin, in twips, while a drag or a key moves it. */
  readonly bottomMarginChange: OutputEmitterRef<number> = output<number>();
  /** A drag ended, or a key moved a margin: the moment to apply the change. */
  readonly marginDragEnd: OutputEmitterRef<void> = output<void>();

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly dir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
  private readonly dragging = signal<RulerMarker | null>(null);
  private readonly ruler = viewChild.required<ElementRef<HTMLElement>>('ruler');

  private readonly geometry = computed(() => {
    const setup = this.pageSetup() ?? null;
    return {
      pageHeight: setup?.pageHeightTwips ?? DEFAULT_PAGE_HEIGHT_TWIPS,
      top: setup?.marginsTwips.top ?? DEFAULT_MARGIN_TWIPS,
      bottom: setup?.marginsTwips.bottom ?? DEFAULT_MARGIN_TWIPS,
      zoom: this.zoom() ?? 1,
      unit: this.unit() ?? 'inch',
    };
  });

  /** @internal */
  protected readonly rulerClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-vertical-ruler${extra ? ` ${extra}` : ''}`;
  });

  /** @internal */
  protected readonly rulerStyle: Signal<Readonly<Record<string, string>>> = computed(() => {
    const { pageHeight, zoom } = this.geometry();
    return {
      position: 'relative',
      width: formatPx(RULER_WIDTH),
      height: formatPx(twipsToPixels(pageHeight) * zoom),
      'background-color': 'transparent',
      overflow: 'visible',
      'user-select': 'none',
      cursor: this.dragging() ? 'ns-resize' : 'default',
      ...this.styles(),
    };
  });

  /** @internal */
  protected readonly ticks: Signal<VerticalRulerTickView[]> = computed(() => {
    const { pageHeight, zoom, unit } = this.geometry();
    return verticalTicks(pageHeight, zoom, unit).map((tick) => ({
      line: {
        position: 'absolute',
        top: formatPx(tick.position),
        'inset-inline-end': '0',
        height: '1px',
        width: formatPx(tick.width),
        'background-color': TICK_COLOR,
      },
      label: tick.label,
      labelStyle: {
        position: 'absolute',
        top: formatPx(tick.position),
        'inset-inline-start': '2px',
        transform: 'translateY(-50%)',
        'font-size': '9px',
        color: TEXT_COLOR,
        'font-family': 'sans-serif',
        'white-space': 'nowrap',
      },
    }));
  });

  /** @internal */
  protected readonly markers: Signal<VerticalRulerMarkerView[]> = computed(() => {
    const { pageHeight, top, bottom, zoom, unit } = this.geometry();
    const t = this.t();
    const editable = this.editable();
    const dragging = this.dragging();
    const unitTwips = unit === 'cm' ? TWIPS_PER_CM : TWIPS_PER_INCH;
    const pageHeightPx = twipsToPixels(pageHeight) * zoom;
    const marker = (type: RulerMarker, value: number, other: number, position: number) => {
      const active = dragging === type;
      const color = active ? MARKER_ACTIVE_COLOR : MARKER_COLOR;
      return {
        type,
        className: `docx-ruler-marker docx-ruler-marker-${type}`,
        style: {
          position: 'absolute',
          top: formatPx(position - 5),
          'inset-inline-end': '0',
          width: formatPx(RULER_WIDTH),
          height: '10px',
          cursor: editable ? 'ns-resize' : 'default',
          'z-index': active ? '10' : '1',
        },
        triangle: {
          position: 'absolute',
          top: '0',
          'inset-inline-end': '2px',
          width: '0',
          height: '0',
          'border-top': '5px solid transparent',
          'border-bottom': '5px solid transparent',
          'border-inline-end': `8px solid ${color}`,
          transition: 'border-inline-end-color 0.1s',
        },
        label: t(type === 'topMargin' ? 'ruler.topMargin' : 'ruler.bottomMargin'),
        value,
        maximum: Math.max(0, pageHeight - other - MIN_CONTENT_TWIPS),
        valueText: `${(value / unitTwips).toFixed(2)} ${unit === 'cm' ? 'cm' : 'in'}`,
      };
    };
    return [
      marker('topMargin', top, bottom, twipsToPixels(top) * zoom),
      marker('bottomMargin', bottom, top, pageHeightPx - twipsToPixels(bottom) * zoom),
    ];
  });

  constructor() {
    const zone = inject(NgZone);
    effect((onCleanup) => {
      const marker = this.dragging();
      if (!marker) return;
      const element = untracked(this.ruler).nativeElement;
      const doc = hostDocumentOf(element);
      const move = (event: MouseEvent) => this.drag(event, marker, element);
      const end = () => {
        this.dragging.set(null);
        this.marginDragEnd.emit();
      };
      zone.runOutsideAngular(() => {
        doc.addEventListener('mousemove', move);
        doc.addEventListener('mouseup', end);
      });
      onCleanup(() => {
        doc.removeEventListener('mousemove', move);
        doc.removeEventListener('mouseup', end);
      });
    });
  }

  /** @internal */
  protected startDrag(event: MouseEvent, marker: RulerMarker): void {
    if (!this.editable()) return;
    event.preventDefault();
    this.dragging.set(marker);
  }

  /** @internal */
  protected onKey(event: KeyboardEvent, marker: RulerMarker): void {
    if (!this.editable() || event.altKey || event.ctrlKey || event.metaKey) return;
    if (!KEYS.includes(event.key)) return;
    event.preventDefault();
    const { pageHeight, top, bottom, unit } = this.geometry();
    const current = marker === 'topMargin' ? top : bottom;
    const other = marker === 'topMargin' ? bottom : top;
    const maximum = Math.max(0, pageHeight - other - MIN_CONTENT_TWIPS);
    const step = event.shiftKey
      ? 1
      : Math.round(unit === 'cm' ? TWIPS_PER_CM / 10 : TWIPS_PER_INCH / 8);
    const next =
      event.key === 'Home'
        ? 0
        : event.key === 'End'
          ? maximum
          : Math.max(0, Math.min(maximum, current + (event.key === 'ArrowUp' ? step : -step)));
    if (next === current) return;
    (marker === 'topMargin' ? this.topMarginChange : this.bottomMarginChange).emit(next);
    this.marginDragEnd.emit();
  }

  private drag(event: MouseEvent, marker: RulerMarker, element: HTMLElement): void {
    const { pageHeight, top, bottom, zoom } = untracked(this.geometry);
    const y = event.clientY - element.getBoundingClientRect().top;
    const position = pixelsToTwips(y / zoom);
    if (marker === 'topMargin') {
      const maximum = pageHeight - bottom - MIN_CONTENT_TWIPS;
      this.topMarginChange.emit(Math.round(Math.max(0, Math.min(position, maximum))));
    } else {
      const maximum = pageHeight - top - MIN_CONTENT_TWIPS;
      this.bottomMarginChange.emit(
        Math.round(Math.max(0, Math.min(pageHeight - position, maximum)))
      );
    }
  }
}
