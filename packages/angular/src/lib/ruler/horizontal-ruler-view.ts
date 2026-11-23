// Presentation-only views of the horizontal ruler: the styles of its zones, ticks, tab stops,
// and indent handles. The indent arithmetic lives in the engine (`ruler-indent.ts`).
import {
  rulerMarginTicks,
  rulerTabPosition,
  type RulerIndent,
  type RulerIndentHandle,
  type RulerPageMetrics,
} from '@docx-editor.dev/core/editor';
import { TWIPS_PER_CM, TWIPS_PER_INCH, formatPx, twipsToPixels } from './ruler-units';

/**
 * A tab stop that the horizontal ruler paints. `position` is in twips from the leading margin of
 * the paragraph (the right one for a right-to-left paragraph).
 *
 * @public
 */
export interface RulerTabStop {
  readonly position: number;
  readonly alignment: 'left' | 'center' | 'right' | 'decimal' | 'bar';
}

/** A style object for an Angular `[style]` binding. @internal */
export type RulerStyle = Readonly<Record<string, string>>;

/** One tick of the horizontal ruler, ready to paint. @internal */
export interface HorizontalRulerTickView {
  readonly line: RulerStyle;
  readonly label: string | null;
  readonly labelStyle: RulerStyle;
}

/** One tab stop of the horizontal ruler, ready to paint. @internal */
export interface HorizontalRulerTabView {
  readonly position: number;
  readonly symbol: string;
  readonly title: string;
  readonly style: RulerStyle;
}

/** One indent handle of the horizontal ruler, ready to paint. @internal */
export interface HorizontalRulerHandleView {
  readonly handle: RulerIndentHandle;
  readonly className: string;
  readonly style: RulerStyle;
  readonly shape: RulerStyle;
  readonly label: string;
  readonly value: number;
  readonly minimum: number;
  readonly maximum: number;
  readonly valueText: string;
}

/** The band that carries the grey margin zones, the ticks, and the labels. */
export const STRIP_HEIGHT = 20;
/** The left box hangs below the strip, so it and the hanging triangle can share an x. */
const BOX_HEIGHT = 6;
/** The height, in px, of the horizontal ruler. @internal */
export const HORIZONTAL_RULER_HEIGHT = STRIP_HEIGHT + BOX_HEIGHT + 2;

const TEXT_COLOR = 'var(--doc-text-muted)';
const TICK_COLOR = 'var(--doc-text-subtle)';
const MARGIN_ZONE_COLOR = 'var(--doc-shadow-subtle)';
const INDENT_COLOR = 'var(--doc-primary)';
const INDENT_HOVER_COLOR = 'var(--doc-primary-hover)';
const INDENT_DISABLED_COLOR = 'var(--doc-text-subtle)';
const TRI_SIZE = 5;
const TRI_HEIGHT = 7;

const TAB_SYMBOLS: Readonly<Record<RulerTabStop['alignment'], string>> = {
  left: 'L',
  center: 'C',
  right: 'R',
  decimal: 'D',
  bar: '|',
};

/** The length of a ruler value for a tooltip, for example `1.25"` or `3.2 cm`. @internal */
export function formatRulerValue(twips: number, unit: 'inch' | 'cm'): string {
  if (unit === 'inch') return `${(twips / TWIPS_PER_INCH).toFixed(2)}"`;
  return `${(twips / TWIPS_PER_CM).toFixed(1)} cm`;
}

/** The style of a grey margin zone. @internal */
export function marginZoneStyle(
  side: 'left' | 'right',
  widthPx: number,
  editable: boolean
): RulerStyle {
  return {
    position: 'absolute',
    top: '0',
    [side]: '0',
    width: formatPx(widthPx),
    height: formatPx(STRIP_HEIGHT),
    'background-color': MARGIN_ZONE_COLOR,
    [side === 'left' ? 'border-right' : 'border-left']: '1px solid var(--doc-shadow-subtle)',
    cursor: editable ? 'ew-resize' : 'default',
    'z-index': '1',
  };
}

/** The ticks, counted from the margin where the paragraph starts. @internal */
export function horizontalTicks(
  page: RulerPageMetrics,
  indent: RulerIndent,
  unit: 'inch' | 'cm',
  zoom: number
): HorizontalRulerTickView[] {
  return rulerMarginTicks(page, indent, unit).map((tick) => {
    const left = formatPx(twipsToPixels(tick.position) * zoom);
    return {
      line: {
        position: 'absolute',
        left,
        bottom: '0',
        width: '1px',
        height: formatPx(tick.height),
        'background-color': TICK_COLOR,
      },
      label: tick.label ?? null,
      labelStyle: {
        position: 'absolute',
        left,
        top: '2px',
        transform: 'translateX(-50%)',
        'font-size': '9px',
        color: TEXT_COLOR,
        'font-family': 'sans-serif',
        'white-space': 'nowrap',
      },
    };
  });
}

/** The tab stop markers. They show the stops, and a double click removes one. @internal */
export function horizontalTabs(
  tabs: readonly RulerTabStop[],
  page: RulerPageMetrics,
  indent: RulerIndent,
  zoom: number
): HorizontalRulerTabView[] {
  return tabs.map((tab) => {
    const at = twipsToPixels(rulerTabPosition(tab.position, page, indent)) * zoom;
    return {
      position: tab.position,
      symbol: TAB_SYMBOLS[tab.alignment] ?? 'L',
      // TODO(i18n): the Vue ruler has this English title too; give it a catalog key in both.
      title: `${tab.alignment} tab at ${(tab.position / TWIPS_PER_INCH).toFixed(2)}"`,
      style: {
        position: 'absolute',
        left: formatPx(at - 5),
        top: formatPx(STRIP_HEIGHT - 12),
        width: '10px',
        height: '12px',
        display: 'flex',
        'align-items': 'center',
        'justify-content': 'center',
        'font-size': '8px',
        'font-weight': '700',
        color: 'var(--doc-text-muted)',
        cursor: 'pointer',
        'user-select': 'none',
      },
    };
  });
}

/** What one indent handle needs to paint itself. @internal */
export interface HandleInput {
  readonly handle: RulerIndentHandle;
  readonly positionPx: number;
  readonly editable: boolean;
  readonly dragging: boolean;
  readonly hovered: boolean;
  readonly label: string;
  readonly value: number;
  readonly pageWidthTwips: number;
  readonly unit: 'inch' | 'cm';
}

/** One of Word's four indent handles: two triangles on the strip, one above, and the box. @internal */
export function handleView(input: HandleInput): HorizontalRulerHandleView {
  const color = !input.editable
    ? INDENT_DISABLED_COLOR
    : input.dragging || input.hovered
      ? INDENT_HOVER_COLOR
      : INDENT_COLOR;
  const width = TRI_SIZE * 2;
  const box = input.handle === 'left';
  const vertical: RulerStyle = box
    ? { top: formatPx(STRIP_HEIGHT + 1), height: formatPx(BOX_HEIGHT) }
    : input.handle === 'firstLine'
      ? { top: '0', height: formatPx(TRI_HEIGHT + 1) }
      : { top: formatPx(STRIP_HEIGHT - TRI_HEIGHT), height: formatPx(TRI_HEIGHT) };
  const triangle = {
    position: 'absolute',
    left: '0',
    width: '0',
    height: '0',
    'border-left': `${TRI_SIZE}px solid transparent`,
    'border-right': `${TRI_SIZE}px solid transparent`,
    transition: 'border-color 0.1s',
  };
  const shape: RulerStyle = box
    ? {
        position: 'absolute',
        left: '1px',
        top: '0',
        width: formatPx(width - 2),
        height: formatPx(BOX_HEIGHT),
        'background-color': color,
        'border-radius': '1px',
        transition: 'background-color 0.1s',
      }
    : input.handle === 'firstLine'
      ? { ...triangle, top: '0', 'border-top': `${TRI_HEIGHT}px solid ${color}` }
      : { ...triangle, bottom: '0', 'border-bottom': `${TRI_HEIGHT}px solid ${color}` };
  return {
    handle: input.handle,
    className: box ? 'docx-ruler-indent docx-ruler-indent--box' : 'docx-ruler-indent',
    style: {
      position: 'absolute',
      left: formatPx(input.positionPx - width / 2),
      width: formatPx(width),
      cursor: input.editable ? 'ew-resize' : 'default',
      'z-index': input.dragging ? '10' : '4',
      'touch-action': 'none',
      ...vertical,
    },
    shape,
    label: input.label,
    value: input.value,
    minimum: -input.pageWidthTwips,
    maximum: input.pageWidthTwips,
    valueText: formatRulerValue(input.value, input.unit),
  };
}

/** The tooltip that shows the value during a drag. @internal */
export function dragTooltipStyle(positionPx: number): RulerStyle {
  return {
    position: 'absolute',
    left: formatPx(positionPx),
    top: '-22px',
    transform: 'translateX(-50%)',
    'background-color': 'var(--doc-text)',
    color: 'var(--doc-on-primary)',
    'font-size': '10px',
    'font-family': 'sans-serif',
    padding: '2px 6px',
    'border-radius': '3px',
    'white-space': 'nowrap',
    'pointer-events': 'none',
    'z-index': '20',
  };
}
