// The design view state of a surface (`report-template-designer` design D6).
//
// The surface does not read `dx:` tags itself, because the tag grammar lives in the
// `template` lane and a plain editor must not load it. The template designer hands the
// surface a `TemplateDesignView`, which turns one control tag into the chrome record the
// painter draws. With no view, the surface paints no marker chrome.
//
// The same state keeps the shown design grid (`report-designer-snap-grid` design D3). The
// grid is paint-level too: it changes no layout, no tree, and no undo history.

import type { DrawingColumnGrid } from '../contracts/drawing-snap.ts';
import { clampColumnGrid, type ContentControlBoundaryRecord } from '@docx-editor.dev/core/layout';
import type { TemplateMarkerChrome, TemplateMarkerChromeMap } from '@docx-editor.dev/core/output';
import type {
  PaginatedSurface,
  SurfaceTypedText,
  SurfaceTypedTextListener,
} from './paginated-surface-contract.ts';

export type { TemplateMarkerChrome, TemplateMarkerChromeMap };

/** Turns content control tags into design view chrome. The template designer supplies it. */
export interface TemplateDesignView {
  /** The chrome of a control with this tag, or null when the tag is not a `dx:` marker. */
  markerOf(tag: string): TemplateMarkerChrome | null;
}

/** The design view of one surface: the view, and the marker chrome of the current layout. */
export interface SurfaceTemplateDesign {
  get(): TemplateDesignView | null;
  set(next: TemplateDesignView | null): void;
  /** The marker chrome for these controls, or undefined when design view is off. */
  markers(controls: readonly ContentControlBoundaryRecord[]): TemplateMarkerChromeMap | undefined;
  /** Set the listener of typed text, such as the designer's typed field rule. */
  setTypedTextListener(listener: SurfaceTypedTextListener | null): void;
  /** Report typed text that the typing commit landed. */
  typed(typed: SurfaceTypedText): void;
  /** The shown design grid, clamped, or null when no grid shows. */
  grid(): DrawingColumnGrid | null;
  /** The members that the surface gives for this state. */
  readonly surfaceMembers: Pick<
    PaginatedSurface,
    'setTemplateDesign' | 'templateDesign' | 'setTypedTextListener' | 'setDesignGrid' | 'designGrid'
  >;
}

function sameGrid(a: DrawingColumnGrid | null, b: DrawingColumnGrid | null): boolean {
  if (a === null || b === null) return a === b;
  return a.columns === b.columns && a.gutterPt === b.gutterPt && a.rowPitchPt === b.rowPitchPt;
}

/**
 * Create the design view state. `beforeChange` and `repaint` run when the view changes, like
 * the paragraph mark toggle: design view is paint-level and changes no geometry.
 */
export function createSurfaceTemplateDesign(
  initial: TemplateDesignView | null,
  beforeChange: () => void,
  repaint: () => void
): SurfaceTemplateDesign {
  let view = initial;
  // One map for each control list: the layout keeps the list identity while no control
  // changes, so a repaint for another reason reuses the map.
  let memo: {
    readonly view: TemplateDesignView;
    readonly controls: readonly ContentControlBoundaryRecord[];
    readonly markers: TemplateMarkerChromeMap;
  } | null = null;
  let typedTextListener: SurfaceTypedTextListener | null = null;
  let grid: DrawingColumnGrid | null = null;
  const setTypedTextListener = (listener: SurfaceTypedTextListener | null): void => {
    typedTextListener = listener;
  };
  const set = (next: TemplateDesignView | null): void => {
    if (next === view) return;
    beforeChange();
    view = next;
    memo = null;
    repaint();
  };
  const setGrid = (next: DrawingColumnGrid | null): void => {
    const clamped = clampColumnGrid(next);
    if (sameGrid(clamped, grid)) return;
    beforeChange();
    grid = clamped;
    repaint();
  };
  return {
    get: () => view,
    grid: () => grid,
    setTypedTextListener,
    surfaceMembers: {
      setTemplateDesign: set,
      templateDesign: () => view,
      setTypedTextListener,
      setDesignGrid: setGrid,
      designGrid: () => grid,
    },
    typed(typed) {
      typedTextListener?.(typed);
    },
    set,
    markers(controls) {
      if (view === null) return undefined;
      if (memo?.view === view && memo.controls === controls) return memo.markers;
      const markers = new Map<string, TemplateMarkerChrome>();
      for (const control of controls) {
        if (control.tag === undefined) continue;
        const marker = view.markerOf(control.tag);
        if (marker) markers.set(control.id, marker);
      }
      memo = { view, controls, markers };
      return markers;
    },
  };
}
