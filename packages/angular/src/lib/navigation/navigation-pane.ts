// The open state, the tab, and the page geometry of the navigation pane. The Angular twin of
// the Vue `useNavigationPane`.
//
// The pane is controlled when the host binds `open` (or `tab`): a request then only emits, and
// the host decides. Otherwise the pane keeps its own state.

import {
  Injector,
  afterNextRender,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot, PageSetup } from '@docx-editor.dev/core/contracts/editor';
import { TWIPS_PER_INCH, ZOOM_MAX, ZOOM_MIN, hostWindowOf } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import {
  NAVIGATION_PANE_WIDTH,
  navigationPaneOverlays,
  navigationPaneReservation,
  navigationShift,
} from './navigation-geometry';
import { injectNavigationLayout } from './navigation-layout';
import { trackWidestPage, type WidestPageTracker } from './navigation-widest-page';
import { visibleInlineEndReservation } from '../review/review-gutter';
import { injectReviewGutter } from '../review/review-gutter-live';

/** A tab of the navigation pane. @public */
export type NavigationTab = 'headings' | 'find' | 'goto';

/** What the pane reads from its inputs. @internal */
export interface NavigationPaneOptions {
  readonly defaultOpen?: boolean;
  readonly open?: boolean;
  readonly defaultTab?: NavigationTab;
  readonly tab?: NavigationTab;
  readonly paneWidth?: number;
}

/** What the pane tells its host. @internal */
export interface NavigationPaneEvents {
  readonly openChange: (open: boolean) => void;
  readonly tabChange: (tab: NavigationTab) => void;
}

/**
 * The state of one navigation pane.
 *
 * @public
 */
export interface NavigationPaneState {
  /** True while the pane is open. */
  readonly open: Signal<boolean>;
  /** Open or close the pane. A controlled pane only emits `openChange`. */
  readonly setOpen: (open: boolean) => void;
  /** Open a closed pane, or close an open one. */
  readonly toggle: () => void;
  /** The selected tab. */
  readonly tab: Signal<NavigationTab>;
  /** Select a tab. A controlled pane only emits `tabChange`. */
  readonly setTab: (tab: NavigationTab) => void;
  /** The width of the panel, in px. */
  readonly paneWidth: Signal<number>;
  /** The left padding, in px, that moves the page clear of the open pane. */
  readonly shift: Signal<number>;
  /**
   * True when the open pane covers the page instead of moving it: the viewport is too narrow
   * to show a readable page beside the pane (see `NAVIGATION_PANE_MIN_PAGE_ROOM`). `shift` is
   * then 0, and the pane closes after a heading or a result is picked.
   */
  readonly overlay: Signal<boolean>;
}

interface PaneGeometry {
  readonly pageSetup: PageSetup | null;
  readonly zoom: number;
  readonly reviewPaneOpen: boolean;
  readonly fitting: boolean;
}

const selectPaneGeometry = (snapshot: EditorSnapshot): PaneGeometry => {
  const mode = snapshot.zoomMode;
  return {
    pageSetup: snapshot.pageSetup ?? null,
    zoom: snapshot.zoom,
    reviewPaneOpen: snapshot.reviewPaneOpen ?? true,
    fitting:
      mode?.type === 'fit' &&
      snapshot.zoom < (mode.maxZoom ?? ZOOM_MAX) &&
      snapshot.zoom > (mode.minZoom ?? ZOOM_MIN),
  };
};

const samePageGeometry = (a: PaneGeometry, b: PaneGeometry) =>
  a.zoom === b.zoom &&
  a.reviewPaneOpen === b.reviewPaneOpen &&
  a.fitting === b.fitting &&
  a.pageSetup?.pageWidthTwips === b.pageSetup?.pageWidthTwips;

/** CSS px for twips, at 96 px to the inch. */
const twipsToPixels = (twips: number): number => (twips / TWIPS_PER_INCH) * 96;

/**
 * Create the pane state in an injection context. `owner` is the pane element: the settle timer
 * of the widest-page reading runs on its window.
 *
 * @internal
 */
export function createNavigationPane(
  options: Signal<NavigationPaneOptions>,
  events: NavigationPaneEvents,
  owner: () => Node | null
): NavigationPaneState {
  const ownOpen = signal(untracked(options).defaultOpen ?? false);
  const ownTab = signal<NavigationTab>(untracked(options).defaultTab ?? 'headings');

  // A new default replaces the pane's own state, as in the Vue pane.
  effect(() => {
    const next = options().defaultOpen;
    if (next !== undefined) untracked(() => ownOpen.set(next));
  });
  effect(() => {
    const next = options().defaultTab;
    if (next !== undefined) untracked(() => ownTab.set(next));
  });

  const open = computed(() => options().open ?? ownOpen());
  const tab = computed(() => options().tab ?? ownTab());
  const paneWidth = computed(() => options().paneWidth ?? NAVIGATION_PANE_WIDTH);

  const setOpen = (next: boolean) => {
    if (untracked(options).open === undefined) ownOpen.set(next);
    events.openChange(next);
  };
  const setTab = (next: NavigationTab) => {
    if (untracked(options).tab === undefined) ownTab.set(next);
    events.tabChange(next);
  };
  const toggle = () => setOpen(!untracked(open));

  const injector = inject(Injector);
  const layout = injectNavigationLayout();
  const editor = injectDocxEditor();
  const geometry = injectEditorState(selectPaneGeometry, samePageGeometry);
  const pageCount = injectEditorState((snapshot) => snapshot.page.total);
  const viewportWidth = signal(0);
  const inlineEndReservation = signal(0);
  const inlineStartReservation = signal(0);
  const widestPage = signal<number | null>(null);
  const lastPageWidthTwips = signal<number | null>(null);

  // The review gutter that the viewport pads by. The gutter settles AFTER the pane state that
  // it follows, so a measurement keyed on the pane state alone reads the previous gutter.
  const reviewGutter = injectReviewGutter();

  // Measure the scroll container again when the pane opens or the review gutter changes. The
  // viewport applies a new gutter in the next render, so measure again after it.
  effect((onCleanup) => {
    const element = layout?.viewport() ?? null;
    open();
    geometry().reviewPaneOpen;
    reviewGutter();
    if (!element) {
      viewportWidth.set(0);
      inlineEndReservation.set(0);
      inlineStartReservation.set(0);
      return;
    }
    const view = hostWindowOf(element);
    const measure = () => {
      viewportWidth.set(element.clientWidth);
      const style = view.getComputedStyle(element);
      // A right-to-left interface opens the pane at the right.
      const rtl = element.getAttribute('data-chrome-dir') === 'rtl';
      const padding = Number.parseFloat(rtl ? style.paddingLeft : style.paddingInlineEnd);
      inlineEndReservation.set(Number.isFinite(padding) ? padding : 0);
      const strip = Number.parseFloat(style.getPropertyValue('--docx-review-gutter-start'));
      inlineStartReservation.set(Number.isFinite(strip) ? strip : 0);
    };
    untracked(measure);
    const rendered = afterNextRender(measure, { injector });
    onCleanup(() => rendered.destroy());
    if (typeof view.ResizeObserver === 'undefined') return;
    const observer = new view.ResizeObserver(measure);
    observer.observe(element);
    onCleanup(() => observer.disconnect());
  });

  effect(() => {
    const pageSetup = geometry().pageSetup;
    if (pageSetup) untracked(() => lastPageWidthTwips.set(pageSetup.pageWidthTwips));
  });

  // The page stack is as wide as its WIDEST page (see `navigation-widest-page.ts`). Read only
  // while the pane is open.
  let tracker: WidestPageTracker | null = null;
  effect((onCleanup) => {
    const instance = editor();
    if (!open() || !instance) return;
    const current = untracked(() =>
      trackWidestPage(instance, (next) => widestPage.set(next), owner)
    );
    tracker = current;
    onCleanup(() => {
      current.dispose();
      if (tracker === current) tracker = null;
    });
  });
  effect(() => {
    pageCount();
    geometry().pageSetup?.pageWidthTwips;
    untracked(() => tracker?.nudge());
  });

  const reservation = computed(() => navigationPaneReservation(paneWidth()));
  const overlay = computed(
    () =>
      open() &&
      navigationPaneOverlays(
        // A scrolling review column counts only its visible marker strip.
        viewportWidth() - visibleInlineEndReservation(reviewGutter(), inlineEndReservation()),
        reservation()
      )
  );
  const shift = computed(() => {
    if (!open() || overlay()) return 0;
    const pageWidthTwips = geometry().pageSetup?.pageWidthTwips ?? lastPageWidthTwips();
    if (pageWidthTwips === null) return 0;
    return navigationShift({
      viewportWidth: viewportWidth(),
      pageWidthPx: Math.max(widestPage() ?? 0, twipsToPixels(pageWidthTwips)) * geometry().zoom,
      reservation: reservation(),
      inlineEndReservation: inlineEndReservation(),
      inlineStartReservation: inlineStartReservation(),
      docked: geometry().fitting,
    });
  });

  effect((onCleanup) => {
    const value = shift();
    untracked(() => layout?.setShift(value));
    onCleanup(() => untracked(() => layout?.setShift(0)));
  });
  effect((onCleanup) => {
    // An overlaying pane reserves nothing: it covers the page.
    const value = open() && !overlay() ? reservation() : 0;
    untracked(() => layout?.setReservation(value));
    onCleanup(() => untracked(() => layout?.setReservation(0)));
  });

  return { open, setOpen, toggle, tab, setTab, paneWidth, shift, overlay };
}

/** How {@link injectNavigationPane} behaves. @public */
export interface NavigationPaneInjectOptions {
  /** The first open state of a pane that keeps its own state. Default: `false`. */
  readonly defaultOpen?: boolean;
  /** The open state. When set, the pane is controlled: `setOpen` only calls `onOpenChange`. */
  readonly open?: boolean;
  /** Called when the pane asks to open or close. */
  readonly onOpenChange?: (open: boolean) => void;
  /** The first tab of a pane that keeps its own state. Default: `'headings'`. */
  readonly defaultTab?: NavigationTab;
  /** The tab. When set, the tab is controlled: `setTab` only calls `onTabChange`. */
  readonly tab?: NavigationTab;
  /** Called when the pane asks for another tab. */
  readonly onTabChange?: (tab: NavigationTab) => void;
  /** The width of the panel, in px. Default: `NAVIGATION_PANE_WIDTH`. */
  readonly paneWidth?: number;
}

/**
 * The state of a navigation pane with no UI: the open state, the tab, and the shift that moves
 * the page clear of the open pane. Use it to build your own pane. The viewport of the root
 * applies the shift. Call it in an injection context. `options` can read signals.
 *
 * @public
 */
export function injectNavigationPane(
  options: () => NavigationPaneInjectOptions = () => ({})
): NavigationPaneState {
  const live = computed(options);
  const layout = injectNavigationLayout();
  return createNavigationPane(
    computed(() => {
      const { defaultOpen, open, defaultTab, tab, paneWidth } = live();
      return { defaultOpen, open, defaultTab, tab, paneWidth };
    }),
    {
      openChange: (open) => untracked(live).onOpenChange?.(open),
      tabChange: (tab) => untracked(live).onTabChange?.(tab),
    },
    () => untracked(() => layout?.viewport() ?? null)
  );
}
