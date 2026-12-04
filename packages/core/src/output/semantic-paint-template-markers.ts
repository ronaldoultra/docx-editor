// Design view chrome for report template markers (`report-template-designer` design D6).
//
// In design view each `dx:` content control shows its kind and data path as a label on its
// start edge, and each row-level `list`, `if`, or `unless` marker shows a bracket in the page
// margin beside the rows it wraps, nested by depth. Both are furniture: absolute-positioned on
// the sheet, `contenteditable=false`, `data-docx-marker`, and `aria-hidden`, so selection,
// save, and export never see them. The output lane does not read `dx:` tags itself: the
// surface hands it one plain record per marker control, and a plain editor hands it none.

import type { ContentControlBoundaryRecord, PageRecord } from '@docx-editor.dev/core/layout';

/** What the design view paints for one marker control. */
export interface TemplateMarkerChrome {
  /** The marker kind, such as `list`. `invalid` when the tag cannot be read. */
  readonly kind: string;
  /** The label text, such as `list dias`. Attacker-derived: painted with `textContent` only. */
  readonly text: string;
  /** True when the tag names a kind that wraps rows (`list`, `if`, `unless`). */
  readonly band: boolean;
}

/** Marker chrome by control node id. Absent means design view is off. */
export type TemplateMarkerChromeMap = ReadonlyMap<string, TemplateMarkerChrome>;

/** The longest label text, in UTF-16 code units. A longer path ends with an ellipsis. */
export const TEMPLATE_MARKER_LABEL_MAX = 80;

/**
 * Height of the marker label, in SCREEN pixels, as `.docx-template-marker-label` draws it
 * (12px of line height plus 1px of padding each side). Like the control label tab, the label
 * is chrome, so its font does not scale with the zoom.
 */
const MARKER_LABEL_HEIGHT = 14;

/** Gap between the text column and the innermost bracket, in layout points. */
const BRACKET_GAP = 4;
/** Distance between two nested brackets, in layout points. */
const BRACKET_STEP = 6;
/** The bracket arm length, in layout points. */
const BRACKET_ARM = 3;

/** Gap between a margin label and its bracket, in screen pixels. */
const MARGIN_LABEL_GAP = 2;
/** The narrowest margin label, in screen pixels. A narrower margin labels the start edge. */
const MARGIN_LABEL_MIN_WIDTH = 24;

/** True when the label of this control goes in the margin beside its band bracket. */
export function isMarginLabelled(
  control: ContentControlBoundaryRecord,
  marker: TemplateMarkerChrome
): boolean {
  return marker.band && control.level === 'row';
}

/** A key for the paint-reuse cache: a different marker set must rebuild the pages. */
export function templateMarkerChromeKey(markers: TemplateMarkerChromeMap | undefined): string {
  if (!markers) return '';
  const entries: string[] = [];
  for (const [id, marker] of markers) entries.push(`${id}=${marker.kind}:${marker.text}`);
  return `tpl:${entries.sort().join(',')}`;
}

/** The label text, cut to `TEMPLATE_MARKER_LABEL_MAX` code units. */
export function templateMarkerLabelText(text: string): string {
  return text.length <= TEMPLATE_MARKER_LABEL_MAX
    ? text
    : `${text.slice(0, TEMPLATE_MARKER_LABEL_MAX - 1)}…`;
}

function furniture(document: Document, className: string): HTMLElement {
  const element = document.createElement('div');
  element.className = className;
  element.dataset.docxMarker = '';
  element.setAttribute('contenteditable', 'false');
  element.setAttribute('aria-hidden', 'true');
  element.style.position = 'absolute';
  element.style.pointerEvents = 'none';
  return element;
}

/**
 * The design label of one control, on the start edge of its first fragment on this page.
 * Null when the control has no fragment here.
 */
export function paintTemplateMarkerLabel(
  document: Document,
  page: PageRecord,
  control: ContentControlBoundaryRecord,
  marker: TemplateMarkerChrome,
  scale: number
): HTMLElement | null {
  const first = control.fragments.find((fragment) => fragment.pageIndex === page.index);
  if (!first) return null;
  const contentLeft = page.contentBox.x - page.box.x;
  const contentTop = page.contentBox.y - page.box.y;
  const label = furniture(document, 'docx-template-marker-label');
  label.dataset.templateKind = marker.kind;
  label.textContent = templateMarkerLabelText(marker.text);
  label.style.left = `${(contentLeft + first.box.x) * scale}px`;
  // The offset does not scale, like the control label tab: see `CONTROL_LABEL_HEIGHT`.
  label.style.top = `${Math.max(0, (contentTop + first.box.y) * scale - MARKER_LABEL_HEIGHT)}px`;
  return label;
}

interface BandOnPage {
  readonly control: ContentControlBoundaryRecord;
  readonly marker: TemplateMarkerChrome;
  readonly top: number;
  readonly bottom: number;
}

/**
 * The band brackets of one page: one bracket per row-level band marker fragment on the page,
 * in the left margin, the outermost band farthest from the text. A band that breaks across
 * pages has one fragment, and so one bracket, on each page. Each bracket also gets its
 * label, in the margin to the left of the bracket.
 */
export function paintTemplateBandBrackets(
  document: Document,
  page: PageRecord,
  controls: readonly ContentControlBoundaryRecord[],
  markers: TemplateMarkerChromeMap,
  scale: number
): HTMLElement[] {
  const bands: BandOnPage[] = [];
  for (const control of controls) {
    if (control.level !== 'row') continue;
    const marker = markers.get(control.id);
    if (!marker?.band) continue;
    const fragment = control.fragments.find((candidate) => candidate.pageIndex === page.index);
    if (!fragment) continue;
    bands.push({
      control,
      marker,
      top: fragment.box.y,
      bottom: fragment.box.y + fragment.box.height,
    });
  }
  if (bands.length === 0) return [];
  // The depth of a band is the number of bands on this page that hold it. Bands on one page
  // are at most a few dozen, so the pairwise scan stays small.
  const depthOf = (band: BandOnPage): number =>
    bands.filter(
      (outer) =>
        outer !== band &&
        outer.control.nestingDepth < band.control.nestingDepth &&
        outer.top <= band.top &&
        outer.bottom >= band.bottom
    ).length;
  const contentLeft = page.contentBox.x - page.box.x;
  const contentTop = page.contentBox.y - page.box.y;
  const depths = bands.map(depthOf);
  const deepest = depths.reduce((most, depth) => Math.max(most, depth), 0);
  const sheetWidth = page.box.width * scale;
  const painted: HTMLElement[] = [];
  const placed: { readonly band: BandOnPage; readonly left: number }[] = [];
  bands.forEach((band, index) => {
    const depth = depths[index]!;
    // The innermost band sits next to the text, so the offset counts from the deepest one.
    const offset = BRACKET_GAP + (deepest - depth) * BRACKET_STEP;
    const bracket = furniture(document, 'docx-template-band-bracket');
    bracket.dataset.templateKind = band.marker.kind;
    bracket.dataset.templateDepth = String(depth);
    bracket.dataset.docxContentControl = band.control.id;
    const left = Math.max(0, contentLeft - offset) * scale;
    bracket.style.left = `${left}px`;
    bracket.style.top = `${(contentTop + band.top) * scale}px`;
    bracket.style.width = `${BRACKET_ARM * scale}px`;
    bracket.style.height = `${Math.max(1, band.bottom - band.top) * scale}px`;
    painted.push(bracket);
    placed.push({ band, left });
  });
  // Margin labels go top to bottom, the outer band first, and each one starts below the
  // label before it, so two bands that start on one row do not paint over each other.
  placed.sort(
    (a, b) => a.band.top - b.band.top || a.band.control.nestingDepth - b.band.control.nestingDepth
  );
  let nextFree = 0;
  for (const { band, left } of placed) {
    const label = furniture(document, 'docx-template-marker-label');
    label.dataset.templateKind = band.marker.kind;
    label.dataset.docxContentControl = band.control.id;
    label.textContent = templateMarkerLabelText(band.marker.text);
    const room = left - MARGIN_LABEL_GAP;
    if (room < MARGIN_LABEL_MIN_WIDTH) {
      // No room in the margin: label the start edge of the rows, like any other marker.
      const first = band.control.fragments.find((fragment) => fragment.pageIndex === page.index);
      label.style.left = `${(contentLeft + (first?.box.x ?? 0)) * scale}px`;
      label.style.top = `${Math.max(0, (contentTop + band.top) * scale - MARKER_LABEL_HEIGHT)}px`;
      painted.push(label);
      continue;
    }
    label.dataset.templatePlacement = 'margin';
    const top = Math.max((contentTop + band.top) * scale, nextFree);
    nextFree = top + MARKER_LABEL_HEIGHT + 1;
    label.style.right = `${sheetWidth - room}px`;
    label.style.top = `${top}px`;
    label.style.maxWidth = `${room}px`;
    painted.push(label);
  }
  return painted;
}
