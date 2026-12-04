// The design view state of a surface (`report-template-designer` design D6).
//
// The surface does not read `dx:` tags itself, because the tag grammar lives in the
// `template` lane and a plain editor must not load it. The template designer hands the
// surface a `TemplateDesignView`, which turns one control tag into the chrome record the
// painter draws. With no view, the surface paints no marker chrome.

import type { ContentControlBoundaryRecord } from '@docx-editor.dev/core/layout';
import type { TemplateMarkerChrome, TemplateMarkerChromeMap } from '@docx-editor.dev/core/output';
import type { SurfaceTypedText, SurfaceTypedTextListener } from './paginated-surface-contract.ts';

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
  return {
    get: () => view,
    setTypedTextListener(listener) {
      typedTextListener = listener;
    },
    typed(typed) {
      typedTextListener?.(typed);
    },
    set(next) {
      if (next === view) return;
      beforeChange();
      view = next;
      memo = null;
      repaint();
    },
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
